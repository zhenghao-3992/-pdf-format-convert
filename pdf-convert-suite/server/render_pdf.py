"""内置 Office → PDF 渲染器。

不依赖 LibreOffice / WPS：用 reportlab 直接排版，保证在没有可用外部引擎的机器上
（例如只装了 libreoffice-core、或缺 snap 权限、或 WPS 不可调用）也能把 Office 文件
转成一份可读的 PDF。

排版是重排而不是原样还原：字号、加粗、表格、图片按顺序落版，复杂版式会被简化。
"""

from __future__ import annotations

import subprocess
from io import BytesIO
from pathlib import Path

A4 = (595.27, 841.89)
MARGIN = 50.0
LINE = 1.45

_FONT: str | None = None


def _font() -> str:
    """挑一个能显示中文的字体；都没有时退回 reportlab 内置的 CJK 字体。"""
    global _FONT
    if _FONT:
        return _FONT

    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    candidates: list[Path] = [
        Path("/usr/share/fonts/truetype/droid/DroidSansFallbackFull.ttf"),
        Path("/usr/share/fonts/truetype/wqy/wqy-microhei.ttf"),
    ]
    for family in ("Noto Sans CJK SC", "Noto Sans SC", "WenQuanYi Micro Hei", "SimHei"):
        try:
            found = subprocess.run(
                ["fc-match", "-f", "%{file}", family],
                capture_output=True, text=True, timeout=10,
            ).stdout.strip()
        except (OSError, subprocess.SubprocessError):
            found = ""
        if found:
            candidates.append(Path(found))

    for path in candidates:
        if not path.exists() or path.suffix.lower() == ".ttc":
            continue
        try:
            pdfmetrics.registerFont(TTFont("CJKBody", str(path)))
            _FONT = "CJKBody"
            return _FONT
        except Exception:
            continue

    from reportlab.pdfbase.cidfonts import UnicodeCIDFont

    pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
    _FONT = "STSong-Light"
    return _FONT


LATIN_FONT = "Helvetica"
LATIN_BOLD = "Helvetica-Bold"


def _is_latin(ch: str) -> bool:
    return 0x20 <= ord(ch) <= 0x7E


def _runs(text: str):
    """把一行拆成拉丁与非拉丁两段，分别用对应字体画，避免 CJK 字体吞掉英文。"""
    buffer = ""
    flag: bool | None = None
    for ch in text:
        cur = _is_latin(ch)
        if flag is None:
            buffer, flag = ch, cur
        elif cur == flag:
            buffer += ch
        else:
            yield buffer, bool(flag)
            buffer, flag = ch, cur
    if buffer:
        yield buffer, bool(flag)


def _run_font(latin: bool, bold: bool) -> str:
    if latin:
        return LATIN_BOLD if bold else LATIN_FONT
    return _font()


def _width(text: str, size: float) -> float:
    from reportlab.pdfbase import pdfmetrics

    total = 0.0
    for run, latin in _runs(str(text)):
        try:
            total += pdfmetrics.stringWidth(run, _run_font(latin, False), size)
        except Exception:
            total += size * 0.5 * len(run)
    return total


def _draw_line(canvas, x: float, y: float, text: str, size: float, bold: bool = False) -> float:
    """逐段回字体画一行，返回总宽度。"""
    from reportlab.pdfbase import pdfmetrics

    for run, latin in _runs(text):
        font = _run_font(latin, bold)
        canvas.setFont(font, size)
        canvas.drawString(x, y, run)
        try:
            x += pdfmetrics.stringWidth(run, font, size)
        except Exception:
            x += size * 0.5 * len(run)
    return x


def _wrap(text: str, size: float, max_width: float) -> list[str]:
    lines: list[str] = []
    for paragraph in str(text).split("\n"):
        current = ""
        for ch in paragraph:
            if _width(current + ch, size) > max_width and current:
                lines.append(current)
                current = ch
            else:
                current += ch
        lines.append(current)
    return lines or [""]


class _Writer:
    """按页落的简易排版器，统一处理翻页。"""

    def __init__(self, path: Path, pagesize=A4) -> None:
        from reportlab.pdfgen import canvas

        self.size = pagesize
        self.canvas = canvas.Canvas(str(path), pagesize=pagesize)
        self.top = pagesize[1] - MARGIN
        self.left = MARGIN
        self.right = pagesize[0] - MARGIN
        self.y = self.top
        self.started = False
        self.warnings: list[str] = []

    def need(self, height: float) -> None:
        if self.y - height < MARGIN:
            self.new_page()

    def new_page(self) -> None:
        self.canvas.showPage()
        self.y = self.top
        self.started = False

    def text(self, value: str, size: float = 11, bold: bool = False,
             indent: float = 0.0, gap: float = 3.0) -> None:
        if not value.strip():
            self.y -= size * 0.6
            return
        font = _font()
        max_width = self.right - self.left - indent
        for line in _wrap(value, size, max_width):
            self.need(size * LINE)
            y = self.y - size
            _draw_line(self.canvas, self.left + indent, y, line, size, bold)
            if bold and not any(_is_latin(c) for c in line):
                # 中文字体没有真正的粗体，用微偏移再画一遗做出加粗观感
                _draw_line(self.canvas, self.left + indent + 0.4, y, line, size, bold)
            self.y -= size * LINE
        self.y -= gap
        self.started = True

    def image(self, blob: bytes, max_width: float | None = None,
              width: float | None = None, height: float | None = None) -> None:
        """按正文流放图：有原尺寸就按原尺寸，超出可用宽度再等比收缩。"""
        size = self._image_size(blob)
        if size is None:
            return
        px_w, px_h = size
        avail = max_width or (self.right - self.left)
        if width and height:
            draw_w, draw_h = float(width), float(height)
            if draw_w > avail:
                draw_h *= avail / draw_w
                draw_w = avail
        else:
            draw_w = float(width) if width else avail
            draw_h = float(height) if height else draw_w * px_h / px_w
        limit = self.top - MARGIN - 40
        if draw_h > limit:
            draw_w *= limit / draw_h
            draw_h = limit
        self.need(draw_h + 8)
        self._draw(blob, self.left, self.y - draw_h, draw_w, draw_h)
        self.y -= draw_h + 10

    def image_at(self, blob: bytes, left: float, top_gap: float,
                 width: float, height: float) -> None:
        """按页面绝对坐标放图：top_gap 是图片上边缘距页面顶端的距离。"""
        if self._image_size(blob) is None:
            return
        self._draw(blob, left, self.size[1] - top_gap - height, width, height)
        self.started = True

    def _draw(self, blob: bytes, x: float, y: float, width: float, height: float) -> None:
        from reportlab.lib.utils import ImageReader

        self.canvas.drawImage(
            ImageReader(BytesIO(blob)), x, y, width=width, height=height, mask="auto"
        )

    def _image_size(self, blob: bytes) -> tuple[int, int] | None:
        try:
            from PIL import Image

            with Image.open(BytesIO(blob)) as img:
                return img.size
        except Exception:
            self.warnings.append("有一张图片无法识别（可能是矢量图或文件损坏），已跳过")
            return None

    def table(self, rows: list[list[str]], size: float = 9.5) -> None:
        from reportlab.lib import colors

        rows = [[("" if c is None else str(c)) for c in row] for row in rows]
        rows = [r for r in rows if any(cell.strip() for cell in r)]
        if not rows:
            return
        cols = max(len(r) for r in rows)
        col_width = (self.right - self.left) / cols
        for row in rows:
            cell_lines = []
            height = 0.0
            for index in range(cols):
                cell = row[index] if index < len(row) else ""
                lines = _wrap(cell, size, col_width - 8)
                cell_lines.append(lines)
                height = max(height, len(lines) * size * 1.3)
            height += 6
            self.need(height)
            self.canvas.setStrokeColor(colors.HexColor("#c8ccd4"))
            self.canvas.setLineWidth(0.5)
            top = self.y
            for col in range(cols + 1):
                self.canvas.line(self.left + col * col_width, top,
                                 self.left + col * col_width, top - height)
            for line_index in range(len(cell_lines[0]) + 1):
                y = top - line_index * size * 1.3 - 3
                if y < top - height:
                    break
                self.canvas.line(self.left, y, self.right, y)
            self.canvas.line(self.left, top - height, self.right, top - height)

            for index, lines in enumerate(cell_lines):
                for line_no, line in enumerate(lines):
                    _draw_line(
                        self.canvas,
                        self.left + index * col_width + 4,
                        top - 3 - (line_no + 1) * size * 1.3 + 3,
                        line,
                        size,
                    )
            self.y = top - height
        self.y -= 8

    def save(self) -> None:
        if not self.started:
            self.canvas.setFont(_font(), 11)
            self.canvas.drawString(self.left, self.top - 12, "（空文档）")
        self.canvas.save()


EMU_PER_PT = 12700.0


def _frame_of(blip):
    """找到图片所在的 wp:inline / wp:anchor 节点。"""
    from docx.oxml.ns import qn

    node = blip.getparent()
    while node is not None:
        if node.tag in (qn("wp:inline"), qn("wp:anchor")):
            return node
        node = node.getparent()
    return None


def _extent_pt(frame) -> tuple[float, float] | None:
    """取图片在文档里的显示尺寸（pt），对应 wp:extent。"""
    from docx.oxml.ns import qn

    if frame is None:
        return None
    extent = frame.find(qn("wp:extent"))
    if extent is None:
        return None
    try:
        return float(extent.get("cx")) / EMU_PER_PT, float(extent.get("cy")) / EMU_PER_PT
    except (TypeError, ValueError):
        return None


def _page_offset_pt(frame) -> tuple[float, float] | None:
    """浮于文字上方且相对页面定位的图片，返回左上角坐标（pt）。"""
    from docx.oxml.ns import qn

    if frame is None or frame.tag != qn("wp:anchor"):
        return None
    values: list[float] = []
    for tag in ("wp:positionH", "wp:positionV"):
        node = frame.find(qn(tag))
        if node is None or node.get("relativeFrom") != "page":
            return None
        offset = node.find(qn("wp:posOffset"))
        if offset is None or not (offset.text or "").strip():
            return None
        try:
            values.append(float(offset.text) / EMU_PER_PT)
        except ValueError:
            return None
    return values[0], values[1]


def _image_blob(document, blip, writer) -> bytes | None:
    """按 a:blip 的关系 id 取图片字节；取不到时记一条提示。"""
    from docx.oxml.ns import qn

    rel_id = blip.get(qn("r:embed"))
    if rel_id:
        part = document.part.related_parts.get(rel_id)
        if part is not None:
            return part.blob
        writer.warnings.append("有一张内嵌图片的引用失效，已跳过")
        return None
    if blip.get(qn("r:link")):
        writer.warnings.append("有一张图片是链接到外部文件而非嵌入文档，内置渲染器读不到，已跳过")
        return None
    writer.warnings.append("有一处图形对象无法识别，已跳过")
    return None


def _docx_to_pdf(src: Path, out: Path, report: dict | None = None) -> Path:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    document = Document(str(src))
    writer = _Writer(out)

    def blocks(parent):
        for child in parent.element.body.iterchildren():
            if child.tag == qn("w:p"):
                yield Paragraph(child, parent)
            elif child.tag == qn("w:tbl"):
                yield Table(child, parent)

    for block in blocks(document):
        if isinstance(block, Table):
            if block._tbl.findall(".//" + qn("a:blip")):
                writer.warnings.append("表格单元格内的图片未输出（内置渲染器只排单元格文字）")
            writer.table([[cell.text for cell in row.cells] for row in block.rows])
            continue

        text = block.text
        size = 11.0
        bold = False
        for run in block.runs:
            if run.font.size:
                try:
                    size = float(run.font.size.pt)
                except Exception:
                    pass
            bold = bool(run.bold) or bold
        style = (block.style.name or "").lower() if block.style else ""
        if style.startswith("heading") or style.startswith("标题"):
            size = max(size, 15.0)
            bold = True
        if style == "title":
            size = 20.0
            bold = True

        for blip in block._p.findall(".//" + qn("a:blip")):
            blob = _image_blob(document, blip, writer)
            if blob is None:
                continue
            frame = _frame_of(blip)
            extent = _extent_pt(frame)
            offset = _page_offset_pt(frame)
            if offset and extent:
                writer.image_at(blob, offset[0], offset[1], extent[0], extent[1])
            else:
                writer.image(
                    blob,
                    width=extent[0] if extent else None,
                    height=extent[1] if extent else None,
                )
        writer.text(text, size=size, bold=bold)

    writer.save()
    if report is not None and writer.warnings:
        report["warnings"] = list(dict.fromkeys(writer.warnings))
    return out


def _xlsx_to_pdf(src: Path, out: Path) -> Path:
    from openpyxl import load_workbook

    workbook = load_workbook(str(src), data_only=True)
    writer = _Writer(out)
    for sheet in workbook.worksheets:
        writer.text(f"工作表：{sheet.title}", size=12, bold=True, gap=6)
        rows = []
        for row in sheet.iter_rows(values_only=True):
            rows.append(list(row))
        if not any(any(c is not None for c in row) for row in rows):
            writer.text("（空表）", size=10)
            continue
        # 行太多时按 35 行分块，避免一次算高度过大
        chunk = 35
        for start in range(0, len(rows), chunk):
            writer.table(rows[start:start + chunk])
    writer.save()
    return out


def _pptx_to_pdf(src: Path, out: Path) -> Path:
    from pptx import Presentation

    prs = Presentation(str(src))
    emu = 914400.0
    first = prs.slides[0] if prs.slides else None
    if first is not None:
        page = (prs.slide_width / emu * 72, prs.slide_height / emu * 72)
    else:
        page = A4
    writer = _Writer(out, pagesize=page)
    scale_x = page[0] / (prs.slide_width or 1)
    scale_y = page[1] / (prs.slide_height or 1)

    for index, slide in enumerate(prs.slides, start=1):
        if index > 1:
            writer.new_page()
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
                size = 14
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.font.size:
                            try:
                                size = float(run.font.size.pt)
                            except Exception:
                                pass
                writer.text(shape.text_frame.text, size=max(9.0, min(size, 28.0)), gap=6)
            elif getattr(shape, "shape_type", None) == 13:  # 图片
                try:
                    writer.image(shape.image.blob, max_width=(writer.right - writer.left) * 0.9)
                except Exception:
                    continue
        writer.text("", size=6)
    writer.save()
    return out


def office_to_pdf(src, out_dir, report: dict | None = None) -> Path:
    """按扩展名分派，返回产出的 PDF 路径；report 用于回传引擎与图片跳过提示。"""
    src = Path(src)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    out = out_dir / f"{src.stem}.pdf"
    ext = src.suffix.lower()

    if ext in (".docx", ".doc"):
        if ext == ".doc":
            raise RuntimeError("内置渲染器只支持 .docx，请先用 WPS/Office 另存为 docx")
        return _docx_to_pdf(src, out, report)
    if ext in (".xlsx", ".xls"):
        if ext == ".xls":
            raise RuntimeError("内置渲染器只支持 .xlsx，请先另存为 xlsx")
        return _xlsx_to_pdf(src, out)
    if ext in (".pptx", ".ppt"):
        if ext == ".ppt":
            raise RuntimeError("内置渲染器只支持 .pptx，请先另存为 pptx")
        return _pptx_to_pdf(src, out)
    raise RuntimeError(f"不支持的文件类型 {ext}")