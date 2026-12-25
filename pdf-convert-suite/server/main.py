"""PDF 转换服务端：HTTP 接口层。

四个接口：
    GET  /api/health                 服务状态与可用转换方向
    POST /api/jobs                   上传文件并提交转换任务
    GET  /api/jobs/{id}              查询任务进度与结果
    GET  /api/jobs/{id}/download     下载产物
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import threading
import time
import uuid
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Optional

from fastapi import Body, FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles

from . import convert as engine

BASE_DIR = Path(__file__).resolve().parent.parent
RUNTIME = Path(os.environ.get("PDFCONV_RUNTIME", BASE_DIR / "runtime"))
UPLOADS = RUNTIME / "uploads"
OUTPUTS = RUNTIME / "outputs"
MAX_MB = int(os.environ.get("PDFCONV_MAX_MB", "100"))
WORKERS = int(os.environ.get("PDFCONV_WORKERS", "2"))
JOB_TTL = int(os.environ.get("PDFCONV_JOB_TTL", "21600"))

app = FastAPI(title="PDF 转换服务", version=engine.VERSION)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

WEB_DIST = BASE_DIR / "web" / "dist"

_jobs: dict[str, dict] = {}
_lock = threading.Lock()
_pool = ThreadPoolExecutor(max_workers=WORKERS)


def _cleanup_locked() -> None:
    """任务过期后连同产物一起清掉，避免运行目录无限增长。"""
    deadline = time.time() - JOB_TTL
    expired = [k for k, v in _jobs.items() if v["created"] < deadline]
    for job_id in expired:
        _jobs.pop(job_id, None)
    for job_id in expired:
        shutil.rmtree(OUTPUTS / job_id, ignore_errors=True)
        for leftover in UPLOADS.glob(job_id + "-*"):
            try:
                leftover.unlink()
            except OSError:
                pass


def _run_job(job_id: str, src: Path, target: str, dpi: int, pptx_mode: str = "auto") -> None:
    with _lock:
        _jobs[job_id].update(status="running", message="正在转换")
    out_dir = OUTPUTS / job_id
    report: dict = {}
    try:
        files = engine.convert(
            src, target, out_dir, dpi=dpi, report=report, pptx_mode=pptx_mode
        )
        if len(files) > 1:
            files = [engine.zip_files(files, out_dir, src.stem)]
        payload = [{"name": f.name, "size": f.stat().st_size} for f in files]
        warnings = report.get("warnings") or []
        message = "转换完成"
        if warnings:
            message = f"转换完成，{len(warnings)} 处内容未输出"
        with _lock:
            _jobs[job_id].update(
                status="succeeded",
                message=message,
                files=payload,
                engine=report.get("engine"),
                warnings=warnings,
                finished=time.time(),
            )
    except engine.ConvertError as exc:
        with _lock:
            _jobs[job_id].update(status="failed", message=str(exc), finished=time.time())
    except Exception as exc:  # 兜底，避免线程里静默失败
        with _lock:
            _jobs[job_id].update(
                status="failed", message=f"转换出错：{exc}", finished=time.time()
            )


@app.get("/api/health")
def health() -> dict:
    return {"ok": True, "service": "pdf-convert", **engine.describe()}


@app.post("/api/engines/test")
def test_engine() -> dict:
    """现场跑一次真实转换，确认 Office 转 PDF 引擎可用。"""
    return engine.test_office_engine(OUTPUTS / "engine-check")


def _open_folder(path: Path) -> dict:
    """在服务器这台机器的文件管理器里打开目录，按平台选可用命令。"""
    if sys.platform.startswith("win"):
        cmds = [["explorer", str(path)]]
    elif sys.platform == "darwin":
        cmds = [["open", str(path)]]
    else:
        cmds = [["xdg-open", str(path)], ["gio", "open", str(path)]]

    errors: list[str] = []
    for cmd in cmds:
        if not shutil.which(cmd[0]):
            errors.append(f"缺少 {cmd[0]}")
            continue
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=15)
        except (OSError, subprocess.SubprocessError) as exc:
            errors.append(f"{cmd[0]}：{exc}")
            continue
        if sys.platform.startswith("win") or proc.returncode == 0:
            return {"ok": True, "path": str(path), "method": cmd[0]}
        tail = (proc.stderr or proc.stdout or "").strip().splitlines()
        errors.append(f"{cmd[0]}：{tail[-1] if tail else '打开失败'}")

    return {
        "ok": False,
        "path": str(path),
        "message": "；".join(errors) or "本机没有可用的文件管理器命令",
    }


@app.post("/api/folders/open")
def open_folder(request: Request, payload: dict | None = Body(default=None)) -> dict:
    """在服务端所在机器上打开输出目录，供网页端按钮调用。"""
    host = (request.client.host if request.client else "") or ""
    if host not in ("127.0.0.1", "::1"):
        raise HTTPException(403, "只允许本机调用这个接口")

    job_id = (payload or {}).get("job_id") if isinstance(payload, dict) else None
    if job_id:
        if not re.fullmatch(r"[0-9a-f]{6,32}", str(job_id)):
            raise HTTPException(400, "任务编号不合法")
        with _lock:
            job = _jobs.get(job_id)
        if not job:
            raise HTTPException(404, "任务不存在或已过期")
        target = OUTPUTS / job_id
        if not target.is_dir():
            raise HTTPException(404, "这个任务的文件夹已经被清理")
    else:
        target = OUTPUTS
        target.mkdir(parents=True, exist_ok=True)

    return _open_folder(target)


@app.post("/api/jobs")
async def create_job(
    file: UploadFile = File(...),
    target: str = Form(...),
    dpi: int = Form(150),
    pptx_mode: str = Form("auto"),
) -> dict:
    name = Path(file.filename or "upload").name
    ext = Path(name).suffix.lower().lstrip(".")
    target = (target or "").lower().strip()

    if ext not in engine.SUPPORTED_SOURCE:
        raise HTTPException(400, f"不支持的文件类型 .{ext}，只接收 PDF 与 Word/Excel/PPT")
    if target not in engine.ALL_TARGETS:
        raise HTTPException(400, f"不支持的目标格式 {target}")
    if ext == "pdf" and target == "pdf":
        raise HTTPException(400, "PDF 转 PDF 没有意义，请改选其他格式")
    if ext != "pdf" and target != "pdf":
        raise HTTPException(400, "Word/Excel/PPT 只能转为 PDF")
    if pptx_mode not in ("auto", "text", "image"):
        raise HTTPException(400, "pptx_mode 只能是 auto、text 或 image")

    data = await file.read()
    if not data:
        raise HTTPException(400, "收到的文件是空的")
    if len(data) > MAX_MB * 1024 * 1024:
        raise HTTPException(413, f"文件超过 {MAX_MB} MB 上限")

    job_id = uuid.uuid4().hex[:12]
    UPLOADS.mkdir(parents=True, exist_ok=True)
    src = UPLOADS / f"{job_id}-{name}"
    src.write_bytes(data)

    with _lock:
        _cleanup_locked()
        _jobs[job_id] = {
            "id": job_id,
            "filename": name,
            "target": target,
            "pptx_mode": pptx_mode,
            "status": "queued",
            "message": "排队中",
            "files": [],
            "engine": None,
            "created": time.time(),
            "finished": None,
        }

    _pool.submit(_run_job, job_id, src, target, dpi, pptx_mode)
    return {"job_id": job_id, "status": "queued"}


@app.get("/api/jobs/{job_id}")
def get_job(job_id: str) -> dict:
    with _lock:
        job = _jobs.get(job_id)
        if not job:
            raise HTTPException(404, "任务不存在或已过期")
        return dict(job)


@app.get("/api/jobs/{job_id}/download")
def download(job_id: str, name: Optional[str] = None):
    with _lock:
        job = _jobs.get(job_id)
    if not job:
        raise HTTPException(404, "任务不存在或已过期")
    if job["status"] != "succeeded":
        raise HTTPException(409, "任务还没有转换成功")
    files = job["files"]
    if name:
        files = [f for f in files if f["name"] == name]
    if not files:
        raise HTTPException(404, "没有可下载的产物")

    path = OUTPUTS / job_id / files[0]["name"]
    if not path.is_file():
        raise HTTPException(404, "产物文件已经不存在，请重新转换")
    return FileResponse(path, filename=files[0]["name"], media_type="application/octet-stream")


if WEB_DIST.is_dir():
    app.mount("/", StaticFiles(directory=str(WEB_DIST), html=True), name="web")
else:
    @app.get("/")
    def web_missing() -> dict:
        return {
            "ok": False,
            "message": "前端还没有构建：进入 web/ 目录执行 npm install && npm run build",
        }


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(
        app,
        host=os.environ.get("PDFCONV_HOST", "127.0.0.1"),
        port=int(os.environ.get("PDFCONV_PORT", "8000")),
    )