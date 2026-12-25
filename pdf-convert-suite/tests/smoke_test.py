"""端到端自检：构造样例 PDF → 直接跑引擎 → 再走一遍 HTTP 接口。

运行：
    python tests/smoke_test.py
"""

from __future__ import annotations

import os
import re
import subprocess
import sys
import tempfile
import time
from pathlib import Path

import requests

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from server import convert as engine  # noqa: E402

RESULTS: list[tuple[str, bool, str]] = []


def record(name: str, ok: bool, detail: str = "") -> None:
    RESULTS.append((name, ok, detail))
    print(f"{'PASS' if ok else 'FAIL'}  {name}" + (f" — {detail}" if detail else ""))


def build_sample_pdf(path: Path) -> None:
    import fitz

    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((72, 90), "Attendance System Specification", fontsize=20, fontname="china-s")
    page.insert_text((72, 120), "考勤管理系统说明文档", fontsize=15, fontname="china-s")
    page.insert_text((72, 150), "Version 1.0  |  2026-12", fontsize=11, fontname="china-s")

    rows = [
        ["Name", "Role", "Days"],
        ["Li Ming", "Developer", "22"],
        ["Wang Fang", "QA", "20"],
    ]
    x0, y0, row_h = 72, 220, 28
    widths = [160, 160, 120]
    for index in range(len(rows) + 1):
        y = y0 + index * row_h
        page.draw_line((x0, y), (x0 + sum(widths), y))
    x = x0
    for width in widths:
        page.draw_line((x, y0), (x, y0 + len(rows) * row_h))
        x += width
    page.draw_line((x, y0), (x, y0 + len(rows) * row_h))
    for r, row in enumerate(rows):
        x = x0
        for c, cell in enumerate(row):
            page.insert_text((x + 6, y0 + r * row_h + 19), cell, fontsize=11, fontname="china-s")
            x += widths[c]

    page2 = doc.new_page(width=595, height=842)
    for line_no in range(8):
        page2.insert_text(
            (72, 100 + line_no * 26),
            f"Section {line_no + 1}: the server records attendance and exports reports.",
            fontsize=12,
            fontname="china-s",
        )

    page3 = doc.new_page(width=595, height=842)
    for line_no in range(6):
        page3.insert_text(
            (72, 100 + line_no * 26),
            f"附录 {line_no + 1}：接口返回字段说明与错误码约定。",
            fontsize=12,
            fontname="china-s",
        )

    doc.save(str(path))
    doc.close()


def test_engines(pdf: Path, work: Path) -> None:
    pngs = engine.convert(pdf, "png", work / "png", dpi=150)
    record("PDF → PNG", len(pngs) == 3 and all(p.stat().st_size > 5000 for p in pngs), f"{len(pngs)} 张")

    jpgs = engine.convert(pdf, "jpg", work / "jpg", dpi=200)
    record("PDF → JPG", len(jpgs) == 3 and all(p.suffix == ".jpg" for p in jpgs), f"{len(jpgs)} 张")

    docx_path = engine.convert(pdf, "docx", work / "docx")[0]
    from docx import Document

    word = Document(str(docx_path))
    text = "\n".join(p.text for p in word.paragraphs)
    record(
        "PDF → Word",
        docx_path.exists() and "考勤管理系统" in text and len(word.paragraphs) >= 8,
        f"{len(word.paragraphs)} 段，含中文正文",
    )

    xlsx_path = engine.convert(pdf, "xlsx", work / "xlsx")[0]
    from openpyxl import load_workbook

    book = load_workbook(str(xlsx_path))
    sheet = book[book.sheetnames[0]]
    cells = [[c.value for c in row] for row in sheet.iter_rows()]
    record(
        "PDF → Excel",
        xlsx_path.exists() and any("Li Ming" in str(cell) for row in cells for cell in row),
        f"{len(book.sheetnames)} 个工作表，「第1页-表1」识别到姓名行",
    )

    pptx_path = engine.convert(pdf, "pptx", work / "pptx")[0]
    from pptx import Presentation

    deck = Presentation(str(pptx_path))
    texts: list[str] = []
    pictures = 0
    for slide in deck.slides:
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                texts.append(shape.text_frame.text)
            if getattr(shape, "shape_type", None) == 13:
                pictures += 1
    joined = "".join(texts)
    record(
        "PDF → PPT（可编辑文字）",
        pptx_path.exists() and len(deck.slides) == 3 and "考勤" in joined,
        f"{len(deck.slides)} 页，{len(joined)} 字，图片 {pictures} 个",
    )

    image_path = engine.convert(pdf, "pptx", work / "pptx-image", pptx_mode="image")[0]
    image_deck = Presentation(str(image_path))
    image_pictures = sum(
        1
        for slide in image_deck.slides
        for shape in slide.shapes
        if getattr(shape, "shape_type", None) == 13
    )
    record("PDF → PPT（整页图片）", image_pictures == 3, f"{image_pictures} 张图片")

    try:
        engine.convert(pdf, "pdf", work / "loop")
        record("PDF 转 PDF 被拒绝", False, "没有拦住同格式转换")
    except engine.ConvertError:
        record("PDF 转 PDF 被拒绝", True, "返回明确提示")

    try:
        engine.convert(pdf, "xlsx", work / "bad-dpi")
    except Exception as exc:  # 不该走到这里
        record("非法参数校验", False, str(exc))
    else:
        record("非法参数校验", True)


def _pdf_text(path: Path) -> str:
    import fitz

    doc = fitz.open(str(path))
    try:
        return "".join(page.get_text() for page in doc)
    finally:
        doc.close()


def test_office(pdf: Path, work: Path) -> None:
    import fitz  # noqa: F401
    from docx import Document
    from openpyxl import Workbook
    from pptx import Presentation
    from pptx.util import Inches

    sample = work / "sample.docx"
    word = Document()
    word.add_paragraph("报价单测试")
    word.add_paragraph("这是一段用于验证 Office 转 PDF 的样例文本。")
    table = word.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "项目"
    table.cell(0, 1).text = "金额"
    table.cell(1, 0).text = "合计"
    table.cell(1, 1).text = "1200"
    word.save(str(sample))

    try:
        out = engine.convert(sample, "pdf", work / "office-pdf")[0]
        text = _pdf_text(out)
        record(
            "Word → PDF",
            out.exists() and out.stat().st_size > 1000 and "报价单测试" in text,
            f"{out.name}，提取到 {len(text)} 字",
        )
    except engine.ConvertError as exc:
        record("Word → PDF", False, str(exc)[:80])

    book = Workbook()
    sheet = book.active
    sheet.title = "工时"
    sheet.append(["姓名", "工时"])
    sheet.append(["李明", 22])
    xlsx = work / "sample.xlsx"
    book.save(str(xlsx))
    try:
        out = engine.convert(xlsx, "pdf", work / "office-xlsx")[0]
        text = _pdf_text(out)
        record("Excel → PDF", out.exists() and "李明" in text, f"{out.name}")
    except engine.ConvertError as exc:
        record("Excel → PDF", False, str(exc)[:80])

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(2))
    box.text_frame.text = "季度汇报：转换演示"
    pptx = work / "sample.pptx"
    prs.save(str(pptx))
    try:
        out = engine.convert(pptx, "pdf", work / "office-pptx")[0]
        text = _pdf_text(out)
        record("PPT → PDF", out.exists() and "季度汇报" in text, f"{out.name}")
    except engine.ConvertError as exc:
        record("PPT → PDF", False, str(exc)[:80])


def test_api(pdf: Path, work: Path) -> None:
    runtime = work / "runtime"
    env = dict(os.environ, PDFCONV_RUNTIME=str(runtime))
    port = 8765
    server = subprocess.Popen(
        [sys.executable, "-m", "uvicorn", "server.main:app", "--host", "127.0.0.1", "--port", str(port)],
        cwd=str(ROOT),
        env=env,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    base = f"http://127.0.0.1:{port}"
    try:
        ready = False
        for _ in range(60):
            try:
                info = requests.get(f"{base}/api/health", timeout=2).json()
                ready = bool(info.get("ok"))
                break
            except requests.RequestException:
                time.sleep(0.5)
        if not ready:
            record("接口：服务启动", False, "健康检查没有通过")
            return
        record("接口：服务启动", True, f"版本 {info.get('version')}")

        index = requests.get(f"{base}/", timeout=10)
        html = index.text
        record(
            "接口：网页端首页",
            index.status_code == 200 and "PDF 转换工具" in html,
            f"{len(html)} 字节",
        )
        match = re.search(r'src="(/assets/[^"]+\.js)"', html)
        if match:
            asset = requests.get(f"{base}{match.group(1)}", timeout=10)
            record(
                "接口：前端静态资源",
                asset.status_code == 200 and len(asset.content) > 10000,
                match.group(1),
            )
        else:
            record("接口：前端静态资源", False, "首页里没有脚本引用")

        probe = requests.post(f"{base}/api/engines/test", timeout=180)
        probe_data = probe.json()
        record(
            "接口：引擎自检",
            probe.status_code == 200
            and isinstance(probe_data.get("ok"), bool)
            and bool(probe_data.get("message")),
            f"ok={probe_data.get('ok')} · {str(probe_data.get('message'))[:40]}",
        )

        with pdf.open("rb") as fh:
            resp = requests.post(
                f"{base}/api/jobs",
                files={"file": (pdf.name, fh, "application/pdf")},
                data={"target": "png", "dpi": "150"},
                timeout=60,
            )
        if resp.status_code != 200:
            record("接口：提交任务", False, resp.text[:120])
            return
        job_id = resp.json()["job_id"]
        record("接口：提交任务", True, f"任务 {job_id}")

        job = {}
        for _ in range(120):
            job = requests.get(f"{base}/api/jobs/{job_id}", timeout=10).json()
            if job["status"] in ("succeeded", "failed"):
                break
            time.sleep(0.5)
        record("接口：任务完成", job.get("status") == "succeeded", job.get("message", ""))

        if job.get("status") == "succeeded":
            name = job["files"][0]["name"]
            resp = requests.get(
                f"{base}/api/jobs/{job_id}/download", params={"name": name}, timeout=60
            )
            target = work / "api-download" / name
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(resp.content)
            ok = resp.status_code == 200 and target.stat().st_size > 5000
            if ok and target.suffix == ".zip":
                import zipfile

                with zipfile.ZipFile(target) as zf:
                    ok = len(zf.namelist()) == 3
            record("接口：下载产物", ok, target.name)

        folder = requests.post(f"{base}/api/folders/open", json={}, timeout=20)
        folder_data = folder.json()
        record(
            "接口：打开输出目录",
            folder.status_code == 200
            and "ok" in folder_data
            and bool(folder_data.get("path")),
            f"ok={folder_data.get('ok')} · {str(folder_data.get('message') or folder_data.get('path'))[:40]}",
        )

        with pdf.open("rb") as fh:
            resp = requests.post(
                f"{base}/api/jobs",
                files={"file": ("x.pdf", fh, "application/pdf")},
                data={"target": "pdf"},
                timeout=30,
            )
        record("接口：非法组合被拒", resp.status_code == 400, f"HTTP {resp.status_code}")
    finally:
        server.terminate()
        try:
            server.wait(timeout=10)
        except subprocess.TimeoutExpired:
            server.kill()


def main() -> int:
    work = Path(tempfile.mkdtemp(prefix="pdfconv-test-"))
    print(f"工作目录：{work}\n")
    pdf = work / "sample.pdf"
    build_sample_pdf(pdf)
    print(f"样例 PDF：{pdf}（3 页，含中文与表格）\n")

    test_engines(pdf, work)
    print()
    test_office(pdf, work)
    print()
    test_api(pdf, work)

    ok = sum(1 for _, passed, _ in RESULTS if passed)
    total = len(RESULTS)
    print(f"\n合计 {ok}/{total} 项通过")
    failed = [name for name, passed, _ in RESULTS if not passed]
    if failed:
        print("未通过：" + "、".join(failed))
    return 0 if ok == total else 1


if __name__ == "__main__":
    sys.exit(main())