"""PDF / Office 双向转换引擎。

对外只暴露三样东西：
    ConvertError   转换失败异常，message 直接展示给客户端
    describe()     返回服务支持的转换方向与本机依赖状态
    convert()      执行一次转换，返回产物文件路径列表
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

VERSION = "1.13.1"

IMAGE_TARGETS = ("png", "jpg")
PDF_TARGETS = IMAGE_TARGETS + ("docx", "xlsx", "pptx")
OFFICE_EXTS = ("doc", "docx", "xls", "xlsx", "ppt", "pptx")
SUPPORTED_SOURCE = ("pdf",) + OFFICE_EXTS
ALL_TARGETS = PDF_TARGETS + ("pdf",)

MIN_DPI, MAX_DPI = 72, 600


class ConvertError(Exception):
    """转换失败；message 直接面向用户展示。"""


def find_office_bin() -> str | None:
    for name in ("soffice", "libreoffice"):
        path = shutil.which(name)
        if path:
            return path
    return None


def libreoffice_info() -> dict:
    binary = find_office_bin()
    if not binary:
        return {"found": False, "path": None, "version": None}
    version = None
    try:
        proc = subprocess.run([binary, "--version"], capture_output=True, text=True, timeout=20)
        text = (proc.stdout or proc.stderr or "").strip()
        version = text.splitlines()[0] if text else None
    except (OSError, subprocess.SubprocessError):
        pass
    return {"found": True, "path": binary, "version": version, "snap": "/snap/" in binary}


def wps_info() -> dict:
    if not sys.platform.startswith("win"):
        return {"available": False, "reason": "仅 Windows 可调用本机 WPS/Office"}
    try:
        import win32com.client  # noqa: F401
    except ImportError:
        return {"available": False, "reason": "未安装 pywin32（pip install pywin32）"}
    return {"available": True, "reason": "已就绪，转换时调用本机 WPS/Office"}


def _has_builtin() -> bool:
    try:
        import reportlab  # noqa: F401
    except ImportError:
        return False
    return True


def describe() -> dict:
    lo = libreoffice_info()
    wps = wps_info()
    preferred = "libreoffice" if lo["found"] else ("wps" if wps["available"] else None)
    return {
        "version": VERSION,
        "pdf_to": list(PDF_TARGETS),
        "office_to": ["pdf"],
        "office_exts": list(OFFICE_EXTS),
        "office_cli": lo["path"],
        "office_com": wps["available"],
        "builtin": _has_builtin(),
        "engines": {"libreoffice": lo, "wps": wps, "preferred": preferred},
    }


def test_office_engine(out_dir) -> dict:
    """现场做一次真实的小转换，判断 Office → PDF 引擎究竟能不能用。"""
    from docx import Document

    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    sample = out_dir / "engine-check.docx"
    word = Document()
    word.add_paragraph("PDF 转换引擎自检")
    word.add_paragraph("这是一份用于验证 Office 转 PDF 的临时文档，可删除。")
    word.save(sample)

    started = time.monotonic()
    report: dict = {}
    try:
        paths = convert(sample, "pdf", out_dir, report=report)
    except ConvertError as exc:
        return {
            "ok": False,
            "engine": None,
            "elapsed": round(time.monotonic() - started, 2),
            "message": str(exc),
        }
    finally:
        sample.unlink(missing_ok=True)

    out = paths[0]
    size = out.stat().st_size if out.exists() else 0
    out.unlink(missing_ok=True)
    return {
        "ok": size > 0,
        "engine": report.get("engine"),
        "elapsed": round(time.monotonic() - started, 2),
        "message": f"引擎可用，产出 {size} 字节 PDF" if size else "引擎没有产出有效文件",
    }


def convert(src, target, out_dir, *, dpi: int = 150, report: dict | None = None,
            pptx_mode: str = "auto") -> list[Path]:
    src = Path(src)
    out_dir = Path(out_dir)
    target = (target or "").lower().strip()
    ext = src.suffix.lower().lstrip(".")

    if not src.is_file():
        raise ConvertError(f"找不到源文件：{src.name}")
    if ext not in SUPPORTED_SOURCE:
        raise ConvertError(f"不支持的文件类型 .{ext}，本服务只处理 PDF 与 Word/Excel/PPT")
    if target not in ALL_TARGETS:
        raise ConvertError(f"不支持的目标格式 {target}，可选：{'、'.join(ALL_TARGETS)}")

    out_dir.mkdir(parents=True, exist_ok=True)

    if ext == "pdf":
        if target in IMAGE_TARGETS:
            return _pdf_to_images(src, out_dir, target, dpi)
        if target == "docx":
            return [_pdf_to_docx(src, out_dir)]
        if target == "xlsx":
            return [_pdf_to_xlsx(src, out_dir)]
        if target == "pptx":
            return [_pdf_to_pptx(src, out_dir, dpi, pptx_mode)]
        raise ConvertError("PDF 转为 PDF 没有意义，请改选图片、Word、Excel 或 PPT")

    if target != "pdf":
        raise ConvertError(f"Word/Excel/PPT 只能转为 PDF；{ext.upper()} 转 {target.upper()} 请先另存为 PDF")
    return [_office_to_pdf(src, out_dir, report)]


def zip_files(files: list[Path], out_dir: Path, stem: str) -> Path:
    """把多个产物打成一个压缩包，客户端只需下载一个文件。"""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    archive = out_dir / f"{stem}.zip"
    with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in files:
            zf.write(f, arcname=Path(f).name)
    return archive


def _check_dpi(dpi: int) -> int:
    try:
        dpi = int(dpi)
    except (TypeError, ValueError):
        raise ConvertError("分辨率必须是 72 到 600 之间的整数") from None
    return max(MIN_DPI, min(MAX_DPI, dpi))


def _open_pdf(src: Path):
    try:
        import fitz
    except ImportError:
        raise ConvertError("服务端缺少 PyMuPDF，无法处理 PDF") from None
    try:
        doc = fitz.open(str(src))
    except Exception as exc:  # 文件损坏、加密等
        raise ConvertError(f"PDF 无法打开：{exc}") from None
    if doc.needs_pass:
        doc.close()
        raise ConvertError("这份 PDF 有密码保护，请先解除密码再转换")
    if doc.page_count == 0:
        doc.close()
        raise ConvertError("PDF 里没有页面")
    return doc


def _pdf_to_images(src: Path, out_dir: Path, fmt: str, dpi: int) -> list[Path]:
    from PIL import Image

    dpi = _check_dpi(dpi)
    doc = _open_pdf(src)
    paths: list[Path] = []
    try:
        for index, page in enumerate(doc, start=1):
            pix = page.get_pixmap(dpi=dpi, alpha=False)
            out = out_dir / f"{src.stem}-第{index}页.{fmt}"
            if fmt == "jpg":
                img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                img.save(out, "JPEG", quality=92)
            else:
                pix.save(str(out))
            paths.append(out)
    finally:
        doc.close()
    if not paths:
        raise ConvertError("没有渲染出任何页面")
    return paths


def _pdf_to_docx(src: Path, out_dir: Path) -> Path:
    from . import pdfout

    doc = _open_pdf(src)
    try:
        return pdfout.to_docx(doc, src, out_dir)
    except ValueError as exc:
        raise ConvertError(str(exc)) from None
    finally:
        doc.close()


def _pdf_to_xlsx(src: Path, out_dir: Path) -> Path:
    from . import pdfout

    doc = _open_pdf(src)
    try:
        return pdfout.to_xlsx(doc, src, out_dir)
    except ValueError as exc:
        raise ConvertError(str(exc)) from None
    finally:
        doc.close()


def _pdf_to_pptx(src: Path, out_dir: Path, dpi: int, mode: str = "auto") -> Path:
    from . import pdfout

    doc = _open_pdf(src)
    try:
        return pdfout.to_pptx(doc, src, out_dir, _check_dpi(dpi), mode)
    finally:
        doc.close()


def _pptx_image_slide(prs, layout, page, dpi: int, tmp: Path, index: int) -> None:
    from pptx.util import Emu

    pix = page.get_pixmap(dpi=dpi, alpha=False)
    img_path = tmp / f"p{index}.png"
    pix.save(str(img_path))
    slide = prs.slides.add_slide(layout)
    scale = min(prs.slide_width / pix.width, prs.slide_height / pix.height)
    width = int(pix.width * scale)
    height = int(pix.height * scale)
    left = int((prs.slide_width - width) / 2)
    top = int((prs.slide_height - height) / 2)
    slide.shapes.add_picture(str(img_path), Emu(left), Emu(top), Emu(width), Emu(height))


def _pptx_text_slide(prs, layout, blocks, tmp: Path) -> None:
    from pptx.dml.color import RGBColor
    from pptx.util import Emu, Pt

    slide = prs.slides.add_slide(layout)
    unit = 12700.0
    for block_no, block in enumerate(blocks):
        x0, y0, x1, y1 = block.get("bbox", (0, 0, 24, 24))
        left = int(x0 * unit)
        top = int(y0 * unit)
        width = max(int((x1 - x0) * unit), int(12 * unit))
        height = max(int((y1 - y0) * unit), int(12 * unit))

        if block.get("type") == 1:
            blob = block.get("image")
            if not blob:
                continue
            ext = block.get("ext", "png")
            img_path = tmp / f"img{page_hash(blob)}{block_no}.{ext}"
            if not img_path.exists():
                img_path.write_bytes(blob)
            slide.shapes.add_picture(str(img_path), Emu(left), Emu(top), Emu(width), Emu(height))
            continue

        lines = block.get("lines", [])
        if not lines:
            continue
        box = slide.shapes.add_textbox(Emu(left), Emu(top), Emu(width), Emu(height))
        frame = box.text_frame
        frame.word_wrap = True
        frame.margin_left = 0
        frame.margin_right = 0
        frame.margin_top = 0
        frame.margin_bottom = 0
        first_para = True
        for line in lines:
            if not "".join(s.get("text", "") for s in line.get("spans", [])).strip():
                continue
            para = frame.paragraphs[0] if first_para else frame.add_paragraph()
            first_para = False
            for span in line.get("spans", []):
                text = span.get("text", "")
                if not text:
                    continue
                run = para.add_run()
                run.text = text
                size = float(span.get("size") or 12)
                run.font.size = Pt(max(6.0, min(size, 72.0)))
                if int(span.get("flags") or 0) & 16:
                    run.font.bold = True
                color = span.get("color")
                if isinstance(color, int) and color >= 0:
                    run.font.color.rgb = RGBColor(
                        (color >> 16) & 0xFF, (color >> 8) & 0xFF, color & 0xFF
                    )


def page_hash(blob: bytes) -> int:
    return abs(hash(blob)) % 10 ** 8


def _stage_root() -> Path:
    """转换暂存目录。

    放在家目录下的非隐藏目录：snap 版 LibreOffice 读不到隐藏目录（如 ~/.config），
    直接对着项目路径转换会报 source file could not be loaded。家目录不可写时退回系统临时目录。
    """
    for candidate in (
        Path.home() / "pdfconv-stage",
        Path(tempfile.gettempdir()) / "pdfconv-stage",
    ):
        try:
            candidate.mkdir(parents=True, exist_ok=True)
        except OSError:
            continue
        if os.access(candidate, os.W_OK):
            return candidate
    raise ConvertError("找不到可写的暂存目录，无法调用 LibreOffice")


def _office_to_pdf(src: Path, out_dir: Path, report: dict | None = None) -> Path:
    expected = out_dir / f"{src.stem}.pdf"
    errors: list[str] = []

    binary = find_office_bin()
    if binary:
        stage = None
        profile = None
        try:
            stage = Path(tempfile.mkdtemp(prefix="pdfconv-", dir=str(_stage_root())))
            staged = stage / f"input{src.suffix.lower()}"
            shutil.copyfile(src, staged)
            profile = Path(tempfile.mkdtemp(prefix="lo-profile-", dir=str(stage)))
            cmd = [
                binary, "--headless", "--norestore",
                f"-env:UserInstallation={profile.as_uri()}",
                "--convert-to", "pdf", "--outdir", str(stage), str(staged),
            ]
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=300)
            produced = stage / "input.pdf"
            if produced.exists():
                shutil.move(str(produced), str(expected))
                if report is not None:
                    report["engine"] = "LibreOffice"
                return expected
            tail = (proc.stderr or proc.stdout or "").strip().splitlines()
            errors.append("LibreOffice：" + ("；".join(tail[-2:]) if tail else "没有产出文件"))
        except subprocess.TimeoutExpired:
            errors.append("LibreOffice：转换超时")
        except OSError as exc:
            errors.append(f"LibreOffice：{exc}")
        finally:
            if stage is not None:
                shutil.rmtree(stage, ignore_errors=True)

    if sys.platform.startswith("win"):
        try:
            _office_to_pdf_com(src, expected)
            if report is not None:
                report["engine"] = "WPS/Office"
            return expected
        except ConvertError as exc:
            errors.append(f"WPS/Office：「{exc}」")
        except Exception as exc:
            errors.append(f"WPS/Office：{exc}")

    try:
        from . import render_pdf

        built = render_pdf.office_to_pdf(src, out_dir, report)
        if report is not None:
            report["engine"] = "内置渲染器"
        return built
    except Exception as exc:
        errors.append(f"内置渲染器：{exc}")

    raise ConvertError(
        "Office 转 PDF 失败。" + "；".join(errors)
        + "。可安装 LibreOffice 完整组件（含 libreoffice-writer）或 WPS，也可检查内置渲染器是否装好 reportlab。"
    )


def _office_to_pdf_com(src: Path, expected: Path) -> None:
    """Windows 下用 WPS / Office 的 COM 接口转换。"""
    try:
        import win32com.client as win32  # type: ignore
    except ImportError:
        raise ConvertError("缺少 pywin32，无法调用 WPS/Office") from None

    ext = src.suffix.lower()
    if ext in (".doc", ".docx"):
        prog_ids = ("KWPS.Application", "Word.Application")
    elif ext in (".xls", ".xlsx"):
        prog_ids = ("KET.Application", "Excel.Application")
    else:
        prog_ids = ("KWPP.Application", "PowerPoint.Application")

    last_error = None
    for prog_id in prog_ids:
        try:
            app = win32.Dispatch(prog_id)
        except Exception as exc:
            last_error = exc
            continue
        try:
            if prog_id.endswith("PowerPoint.Application"):
                app.Visible = True
                doc = app.Presentations.Open(str(src.resolve()), WithWindow=False)
                doc.SaveAs(str(expected.resolve()), 32)
                doc.Close()
            elif prog_id.endswith("Excel.Application"):
                app.Visible = False
                doc = app.Workbooks.Open(str(src.resolve()))
                doc.ExportAsFixedFormat(0, str(expected.resolve()))
                doc.Close(False)
            else:
                app.Visible = False
                doc = app.Documents.Open(str(src.resolve()))
                doc.SaveAs(str(expected.resolve()), 17)
                doc.Close(False)
            return
        except Exception as exc:
            last_error = exc
        finally:
            try:
                app.Quit()
            except Exception:
                pass

    raise ConvertError(f"转换失败：{last_error}")