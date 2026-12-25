"""命令行客户端：与服务端同一套接口，适合批量转换和脚本调用。

用法：
    python -m client.cli health
    python -m client.cli convert 报告.pdf --to png --dpi 200 --out ./out
    python -m client.cli convert 表格.xlsx --to pdf --out ./out
"""

from __future__ import annotations

import argparse
import os
import sys
import time
from pathlib import Path

import requests

DEFAULT_SERVER = os.environ.get("PDFCONV_SERVER", "http://127.0.0.1:8000")
POLL_INTERVAL = 0.5
TIMEOUT_SECONDS = 600


def _server(args) -> str:
    return args.server.rstrip("/")


def cmd_health(args) -> int:
    try:
        resp = requests.get(f"{_server(args)}/api/health", timeout=5)
        resp.raise_for_status()
    except requests.RequestException as exc:
        print(f"连不上服务端 {_server(args)}：{exc}")
        return 1
    info = resp.json()
    print(f"服务正常，版本 {info.get('version')}")
    print(f"PDF 可转为：{'、'.join(info.get('pdf_to', []))}")
    print(f"Office 可转为：{'、'.join(info.get('office_to', []))}")
    engine_name = info.get("office_cli") or ("WPS/Office COM" if info.get("office_com") else "未检测到")
    print(f"Office 转 PDF 引擎：{engine_name}")
    return 0


def _submit(server: str, path: Path, target: str, dpi: int) -> str:
    with path.open("rb") as fh:
        resp = requests.post(
            f"{server}/api/jobs",
            files={"file": (path.name, fh, "application/octet-stream")},
            data={"target": target, "dpi": str(dpi)},
            timeout=120,
        )
    if resp.status_code != 200:
        raise RuntimeError(resp.json().get("detail", resp.text))
    return resp.json()["job_id"]


def _wait(server: str, job_id: str) -> dict:
    deadline = time.time() + TIMEOUT_SECONDS
    while time.time() < deadline:
        resp = requests.get(f"{server}/api/jobs/{job_id}", timeout=30)
        resp.raise_for_status()
        job = resp.json()
        if job["status"] in ("succeeded", "failed"):
            return job
        print(f"  {job['status']}…", end="\r", flush=True)
        time.sleep(POLL_INTERVAL)
    raise RuntimeError("等待转换超时")


def _download(server: str, job: dict, out_dir: Path) -> list[Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    saved: list[Path] = []
    for item in job["files"]:
        resp = requests.get(
            f"{server}/api/jobs/{job['id']}/download",
            params={"name": item["name"]},
            timeout=120,
        )
        resp.raise_for_status()
        target = out_dir / item["name"]
        target.write_bytes(resp.content)
        saved.append(target)
    return saved


def cmd_convert(args) -> int:
    out_dir = Path(args.out).expanduser().resolve()
    failures = 0
    for raw in args.files:
        path = Path(raw).expanduser()
        if not path.is_file():
            print(f"跳过：找不到 {path}")
            failures += 1
            continue
        print(f"转换 {path.name} → {args.to.upper()}")
        try:
            job_id = _submit(_server(args), path, args.to, args.dpi)
            job = _wait(_server(args), job_id)
        except (RuntimeError, requests.RequestException) as exc:
            print(f"失败：{exc}")
            failures += 1
            continue
        if job["status"] != "succeeded":
            print(f"失败：{job['message']}")
            failures += 1
            continue
        for saved in _download(_server(args), job, out_dir):
            print(f"已保存：{saved}")

    if failures:
        print(f"完成，{failures} 个文件失败")
        return 1
    print("全部完成")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="pdf-convert", description="PDF / Office 转换命令行客户端")
    parser.add_argument("--server", default=DEFAULT_SERVER, help=f"服务端地址，默认 {DEFAULT_SERVER}")
    sub = parser.add_subparsers(dest="command", required=True)

    sub.add_parser("health", help="检查服务端状态与可用格式")

    convert = sub.add_parser("convert", help="提交文件转换")
    convert.add_argument("files", nargs="+", help="一个或多个待转换文件")
    convert.add_argument("--to", required=True, help="目标格式：png/jpg/docx/xlsx/pptx/pdf")
    convert.add_argument("--dpi", type=int, default=150, help="转图片或 PPT 时的分辨率，默认 150")
    convert.add_argument("--out", default="./converted", help="产物保存目录，默认 ./converted")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if args.command == "health":
        return cmd_health(args)
    return cmd_convert(args)


if __name__ == "__main__":
    sys.exit(main())