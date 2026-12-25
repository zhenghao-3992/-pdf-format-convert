"""PDF → Word / Excel / PPT 的内容重建（1.7.0 起由 convert.py 调用）。

早期版本把每个文字片段（span）当成一段：表格里一格一个字、竖线分隔符单独成段、
表格骨架整体丢失，转出来的 Word 页数翻倍且读不成句，Excel 丢掉表格外的文字，
PPT 文本框互相压字。这里改为：

1. 按基线把同一水平线上的片段拼成整行，再按行距与缩进聚成段落；行内相距较远的
   片段（表格相邻单元格）单独成块，供 PPT 按原坐标摆放；
2. 用 pdfplumber 识别表格区域，去掉整列/整行都为空的伪列，再重建 Word 表格与
   Excel 工作表，列宽按内容长度分配；
3. 表格之外的文字与表格同时输出，不再因为页里有表格就整页丢弃文字；
4. PPT 每块文字一个文本框，按原始坐标与字号摆放，宽度留余量，避免压字。
"""

from __future__ import annotations

import re
import shutil
import tempfile
from pathlib import Path

NOISE_TEXT = {"|", "｜", "||", "●", "·", "•", "◦", "▪", "■", "◆", "—", "–", "-", "﹒"}
PAGE_NO = re.compile(r"^[\s—–\-－_.]{0,4}\d{1,4}[\s—–\-－_.]{0,4}$")
SECTION_NO = re.compile(r"^\d{1,2}[.、]$")
GAP_SPLIT = 14.0


# ---------------------------------------------------------------- 公共解析

def _inside(bbox, boxes, pad: float = 1.0) -> bool:
    cx = (bbox[0] + bbox[2]) / 2.0
    cy = (bbox[1] + bbox[3]) / 2.0
    for x0, y0, x1, y1 in boxes:
        if x0 - pad <= cx <= x1 + pad and y0 - pad <= cy <= y1 + pad:
            return True
    return False


def _is_noise(text: str) -> bool:
    value = text.strip()
    if not value:
        return True
    if value in NOISE_TEXT:
        return True
    if len(value) <= 8 and PAGE_NO.match(value):
        return True
    return False


def _normalize(text: str) -> str:
    """竖线分隔符两侧补空格，压缩多余空白，避免文字黏在一起。"""
    text = re.sub(r"[|｜]+", " | ", text)
    text = re.sub(r"[ \t]{2,}", " ", text)
    text = re.sub(r"(?:\s*\|\s*){2,}", " | ", text)
    return text.strip()


def _build_parts(spans) -> list[dict]:
    parts: list[dict] = []
    for span in spans:
        text = span.get("text", "")
        if not text:
            continue
        x0, x1 = span["bbox"][0], span["bbox"][2]
        size = float(span.get("size") or 10.0)
        bold = bool(int(span.get("flags") or 0) & 16)
        if parts and x0 - parts[-1]["right"] <= GAP_SPLIT:
            gap = x0 - parts[-1]["right"]
            join = ""
            if gap > 1.2:
                left_char = parts[-1]["text"][-1:]
                right_char = text[:1]
                if (
                    left_char.isascii()
                    and left_char.isalnum()
                    and right_char.isascii()
                    and right_char.isalnum()
                ):
                    join = " "
            parts[-1]["text"] += join + text
            parts[-1]["right"] = max(parts[-1]["right"], x1)
            parts[-1]["size"] = max(parts[-1]["size"], size)
            parts[-1]["bold"] = parts[-1]["bold"] or bold
        else:
            parts.append(
                {
                    "text": text,
                    "left": x0,
                    "right": x1,
                    "size": size,
                    "bold": bold,
                    "color": span.get("color"),
                }
            )
    for part in parts:
        part["text"] = _normalize(part["text"]) if "|" in part["text"] else part["text"]
    return parts


def _dominant(spans, key):
    """按字符数取出现最多的取值（颜色、字体）。"""
    votes: dict = {}
    for span in spans:
        value = span.get(key)
        votes[value] = votes.get(value, 0) + len(span.get("text", ""))
    if not votes:
        return None
    return max(votes.items(), key=lambda pair: pair[1])[0]


def _page_rows(page, skip_boxes=()) -> list[dict]:
    """把一页文字整理成视觉行（表格区域内的文字按 skip_boxes 排除）。"""
    spans = []
    for block in page.get_text("dict").get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                if not span.get("text", "").strip():
                    continue
                if skip_boxes and _inside(span["bbox"], skip_boxes):
                    continue
                spans.append(span)
    if not spans:
        return []

    spans.sort(key=lambda s: ((s["bbox"][1] + s["bbox"][3]) / 2.0, s["bbox"][0]))
    grouped: list[dict] = []
    for span in spans:
        y0, y1 = span["bbox"][1], span["bbox"][3]
        center = (y0 + y1) / 2.0
        height = max(y1 - y0, 1.0)
        for row in grouped:
            if abs(row["center"] - center) <= max(1.6, 0.45 * height):
                row["spans"].append(span)
                row["center"] = (row["center"] + center) / 2.0
                row["top"] = min(row["top"], y0)
                row["bottom"] = max(row["bottom"], y1)
                break
        else:
            grouped.append({"center": center, "top": y0, "bottom": y1, "spans": [span]})

    rows: list[dict] = []
    for row in grouped:
        spans_sorted = sorted(row["spans"], key=lambda s: s["bbox"][0])
        parts = _build_parts(spans_sorted)
        if not parts:
            continue
        text = ""
        previous = None
        for part in parts:
            if previous is not None and part["left"] - previous["right"] > GAP_SPLIT:
                text += " "
            text += part["text"]
            previous = part
        text = _normalize(text)
        if not text:
            continue
        rows.append(
            {
                "text": text,
                "parts": parts,
                "top": row["top"],
                "bottom": row["bottom"],
                "left": parts[0]["left"],
                "right": max(part["right"] for part in parts),
                "size": max(part["size"] for part in parts),
                "bold": any(part["bold"] for part in parts),
                "color": _dominant(spans_sorted, "color"),
                "font": _dominant(spans_sorted, "font"),
            }
        )
    rows.sort(key=lambda r: (r["top"], r["left"]))
    return rows


def _continues(prev: dict, row: dict) -> bool:
    gap = row["top"] - prev["bottom"]
    height = max(prev["bottom"] - prev["top"], row["bottom"] - row["top"], 8.0)
    if gap > 0.9 * height:
        return False
    if abs(row["size"] - prev["size"]) > 2.5:
        return False
    if row["left"] - prev["left"] > 24:
        return False
    return True


def _concat(text: str, addition: str) -> str:
    """同一段落内的两行用换行符连接，保留原件的断行与字段边界。"""
    text = text.rstrip("\n")
    addition = addition.strip()
    if not text:
        return addition
    return text + "\n" + addition


def _paragraphs(rows) -> list[dict]:
    """把视觉行聚成段落，丢弃页码、分隔符号这类噪声行。"""
    paras: list[dict] = []
    for row in rows:
        text = row["text"].strip()
        if _is_noise(text):
            continue
        if SECTION_NO.match(text):
            paras.append(
                {"prefix": text, "text": "", **{k: v for k, v in row.items() if k != "text"}}
            )
            continue
        if paras and _continues(paras[-1], row):
            prev = paras[-1]
            prev["text"] = _concat(prev["text"], text)
            prev["bottom"] = row["bottom"]
            prev["size"] = max(prev["size"], row["size"])
            prev["bold"] = prev["bold"] or row["bold"]
            continue
        paras.append({"prefix": "", **row})

    result: list[dict] = []
    for para in paras:
        text = _normalize(para.pop("prefix", "") + para["text"])
        if text:
            result.append({**para, "text": text})
    return result


def _page_tables(plumber_page):
    """返回 [(bbox, rows, columns)]；rows 已去掉整列/整行为空的伪列与空行。"""
    if plumber_page is None:
        return []
    try:
        found = plumber_page.find_tables()
    except Exception:
        return []
    tables = []
    for table in found:
        try:
            raw = table.extract()
        except Exception:
            continue
        if not raw:
            continue
        rows = [
            ["" if cell is None else str(cell).replace("\n", " ").strip() for cell in row]
            for row in raw
        ]
        rows = [row for row in rows if any(cell.strip() for cell in row)]
        if not rows:
            continue
        ncols = max(len(row) for row in rows)
        rows = [row + [""] * (ncols - len(row)) for row in rows]
        keep = [c for c in range(ncols) if any(row[c].strip() for row in rows)]
        if not keep:
            continue
        rows = [[row[c] for c in keep] for row in rows]
        columns = list(getattr(table, "columns", []) or [])
        tables.append((tuple(table.bbox), rows, columns))
    return tables


# ---------------------------------------------------------------- Word

SANS_FONT = "Noto Sans CJK SC"
_FONT_HINTS = (
    ("song", "宋体"),
    ("宋体", "宋体"),
    ("simsun", "宋体"),
    ("serif", "宋体"),
    ("kai", "楷体"),
    ("楷体", "楷体"),
    ("hei", "黑体"),
    ("黑体", "黑体"),
    ("fang", "仿宋"),
    ("仿宋", "仿宋"),
)


def _docx_font(pdf_font: str) -> str:
    name = (pdf_font or "").lower()
    for key, family in _FONT_HINTS:
        if key in name:
            return family
    return SANS_FONT


def _apply_font(run, family: str) -> None:
    from docx.oxml.ns import qn

    run.font.name = family
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn("w:eastAsia"), family)


def _page_spans(page) -> list[dict]:
    spans = []
    for block in page.get_text("dict").get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                text = span.get("text", "")
                if not text.strip():
                    continue
                font = span.get("font") or ""
                spans.append(
                    {
                        "text": text,
                        "bbox": span["bbox"],
                        "size": float(span.get("size") or 10.0),
                        "bold": bool(int(span.get("flags") or 0) & 16)
                        or "bold" in font.lower()
                        or "black" in font.lower(),
                        "color": span.get("color"),
                        "font": font,
                    }
                )
    return spans


def _spans_in(spans, bbox) -> list[dict]:
    x0, y0, x1, y1 = bbox
    picked = []
    for span in spans:
        sx0, sy0, sx1, sy1 = span["bbox"]
        cx = (sx0 + sx1) / 2.0
        cy = (sy0 + sy1) / 2.0
        if x0 - 0.5 <= cx <= x1 + 0.5 and y0 - 0.5 <= cy <= y1 + 0.5:
            picked.append(span)
    return picked


def _cell_lines(spans) -> list[dict]:
    groups = []
    for span in sorted(spans, key=lambda s: ((s["bbox"][1] + s["bbox"][3]) / 2.0, s["bbox"][0])):
        cy = (span["bbox"][1] + span["bbox"][3]) / 2.0
        height = max(span["bbox"][3] - span["bbox"][1], 1.0)
        for group in groups:
            if abs(group["cy"] - cy) <= max(1.5, 0.45 * height):
                group["spans"].append(span)
                break
        else:
            groups.append({"cy": cy, "spans": [span]})

    lines = []
    for group in groups:
        pieces = []
        previous = None
        for span in sorted(group["spans"], key=lambda s: s["bbox"][0]):
            if previous is not None and span["bbox"][0] - previous > 1.2:
                pieces.append(" ")
            pieces.append(span["text"])
            previous = span["bbox"][2]
        text = "".join(pieces).strip()
        if not text:
            continue
        lines.append(
            {
                "text": text,
                "size": max(span["size"] for span in group["spans"]),
                "bold": any(span["bold"] for span in group["spans"]),
                "color": _dominant(group["spans"], "color"),
                "font": _dominant(group["spans"], "font"),
            }
        )
    return lines


def _make_sampler(page):
    """按 PDF 坐标取渲染像素，用来还原单元格底色。"""
    pix = page.get_pixmap(dpi=72, alpha=False)
    width, height, channels, data = pix.width, pix.height, pix.n, pix.samples

    def sample(x, y):
        px, py = int(x), int(y)
        if not (0 <= px < width and 0 <= py < height):
            return (255, 255, 255)
        index = (py * width + px) * channels
        return (data[index], data[index + 1], data[index + 2])

    return sample


def _sample_bg(sampler, bbox):
    x0, y0, x1, y1 = bbox
    if x1 - x0 < 4 or y1 - y0 < 4:
        return (255, 255, 255)
    votes: dict = {}
    for fx in (0.2, 0.35, 0.5, 0.65, 0.8):
        for fy in (0.2, 0.5, 0.8):
            color = sampler(x0 + (x1 - x0) * fx, y0 + (y1 - y0) * fy)
            key = tuple(value // 16 * 16 for value in color)
            votes[key] = votes.get(key, 0) + 1
    return max(votes.items(), key=lambda pair: pair[1])[0]


def _docx_tables(plumber_page, spans, sampler) -> list[dict]:
    """按原表格的网格与单元格坐标还原，保留合并单元格、底色与文字样式。"""
    if plumber_page is None:
        return []
    try:
        found = plumber_page.find_tables()
    except Exception:
        return []
    tables = []
    for table in found:
        cells_all = [cell for row in table.rows for cell in row.cells if cell]
        if not cells_all:
            continue
        xs = sorted({round(cell[0], 2) for cell in cells_all} | {round(cell[2], 2) for cell in cells_all})
        if len(xs) < 3:
            # 单列、整页底色板都会被 pdfplumber 当表格，这里直接排除
            continue
        if len({round(row.bbox[1], 2) for row in table.rows}) < 3:
            continue
        rows_out = []
        for row in table.rows:
            cells_out = []
            for cell in row.cells:
                if not cell:
                    continue
                start = xs.index(round(cell[0], 2))
                end = xs.index(round(cell[2], 2))
                if end <= start:
                    continue
                inner = _spans_in(spans, cell)
                lines = [line for line in _cell_lines(inner) if line["text"].strip()]
                if not lines:
                    continue
                cells_out.append(
                    {
                        "start": start,
                        "end": end,
                        "bbox": tuple(cell),
                        "lines": lines,
                        "bg": _sample_bg(sampler, cell),
                    }
                )
            if cells_out:
                rows_out.append(cells_out)
        if rows_out:
            tables.append({"bbox": tuple(table.bbox), "xs": xs, "rows": rows_out})
    return tables



# Word 里的线条与形状（1.11.0）：把 PDF 的矢量图层按页坐标锚定成 behindDoc 形状

_WORD_NS = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
)


def _shapes_for_page(page, skip_boxes, page_width, limit: int = 220) -> list[dict]:
    """抽取页面上的直线、矩形、色块等矢量图元（表格区域交给 Word 表格本身）。"""
    try:
        drawings = page.get_drawings()
    except Exception:
        return []
    page_height = page.rect.height
    shapes = []
    for drawing in drawings:
        rect = drawing.get("rect")
        if rect is None:
            continue
        x0, y0, x1, y1 = rect.x0, rect.y0, rect.x1, rect.y1
        w, h = x1 - x0, y1 - y0
        if w < 0.6 and h < 0.6:
            continue
        if w > page_width * 0.98 and h > page_height * 0.98:
            continue
        if skip_boxes and _inside((x0, y0, x1, y1), skip_boxes, pad=1.0):
            continue
        fill = _rgb(drawing.get("fill"))
        stroke = _rgb(drawing.get("color"))
        line_width = float(drawing.get("width") or 1.0)
        if fill is None and stroke is None:
            continue
        if fill is not None and min(fill) > 248 and stroke is None:
            continue
        if fill is None and stroke is not None and (w < 1.5 or h < 1.5):
            # 细直线：按 1pt 扁矩形落地
            if w < h:
                x0 -= 0.4
                w = max(w, 0.8)
            else:
                y0 -= 0.4
                h = max(h, 0.8)
            fill = stroke
            stroke = None
            line_width = 0.0
        if fill is None and stroke is None:
            continue
        kinds = {item[0] for item in (drawing.get("items") or []) if item}
        ellipse = kinds == {"c"} and abs(w - h) <= max(2.0, 0.08 * max(w, h))
        if len(shapes) >= limit:
            break
        shapes.append(
            {
                "x": x0,
                "y": y0,
                "w": max(w, 0.6),
                "h": max(h, 0.6),
                "fill": fill,
                "line": stroke,
                "line_width": line_width,
                "ellipse": ellipse,
            }
        )
    return shapes


def _shape_xml(uid: int, shape: dict) -> str:
    emu = 12700.0
    x = int(shape["x"] * emu)
    y = int(shape["y"] * emu)
    cx = int(shape["w"] * emu)
    cy = int(shape["h"] * emu)
    if shape.get("fill"):
        fill_xml = '<a:solidFill><a:srgbClr val="%02X%02X%02X"/></a:solidFill>' % tuple(shape["fill"])
    else:
        fill_xml = '<a:noFill/>'
    if shape.get("line"):
        line_xml = '<a:ln w="%d"><a:solidFill><a:srgbClr val="%02X%02X%02X"/></a:solidFill></a:ln>' % (
            max(int(shape["line_width"] * emu), 6350),
            shape["line"][0],
            shape["line"][1],
            shape["line"][2],
        )
    else:
        line_xml = '<a:ln><a:noFill/></a:ln>'
    template = (
        '<w:drawing %s>'
        '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        'relativeHeight="%d" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="page"><wp:posOffset>%d</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="page"><wp:posOffset>%d</wp:posOffset></wp:positionV>'
        '<wp:extent cx="%d" cy="%d"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        '<wp:wrapNone/>'
        '<wp:docPr id="%d" name="Shape %d"/>'
        '<a:graphic><a:graphicData '
        'uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        '<wps:wsp><wps:cNvSpPr/><wps:spPr>'
        '<a:xfrm><a:off x="0" y="0"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
        '<a:prstGeom prst="%s"><a:avLst/></a:prstGeom>'
        '%s%s'
        '</wps:spPr><wps:bodyPr/></wps:wsp>'
        '</a:graphicData></a:graphic>'
        '</wp:anchor></w:drawing>'
    )
    prst = "ellipse" if shape.get("ellipse") else "rect"
    return template % (_WORD_NS, uid, x, y, cx, cy, uid, uid, cx, cy, prst, fill_xml, line_xml)


def _emit_shapes(word, shapes, start_id: int) -> None:
    from docx.oxml import parse_xml
    from docx.shared import Pt

    paragraph = word.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    run = paragraph.add_run()
    for index, shape in enumerate(shapes):
        xml = _shape_xml(start_id + index, shape)
        run._r.append(parse_xml(xml.encode("utf-8")))


def to_docx(doc, src: Path, out_dir: Path) -> Path:
    import pdfplumber
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt

    word = Document()
    section = word.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = section.right_margin = Cm(2.0)
    section.top_margin = section.bottom_margin = Cm(1.8)

    normal = word.styles["Normal"]
    normal.font.name = SANS_FONT
    normal.font.size = Pt(10.5)
    try:
        normal.element.rPr.rFonts.set(qn("w:eastAsia"), SANS_FONT)
    except Exception:
        pass

    usable_cm = 17.0
    page_width = doc[0].rect.width
    emitted = 0
    with pdfplumber.open(str(src)) as pdf:
        pages = pdf.pages
        for index in range(doc.page_count):
            page = doc[index]
            plumber_page = pages[index] if index < len(pages) else None
            spans = _page_spans(page)
            sampler = _make_sampler(page)
            tables = _docx_tables(plumber_page, spans, sampler)
            boxes = [table["bbox"] for table in tables]
            elements = [(table["bbox"][1], "table", table) for table in tables]
            for para in _paragraphs(_page_rows(page, boxes)):
                elements.append((para["top"], "text", para))
            elements.sort(key=lambda item: item[0])
            for _, kind, payload in elements:
                if kind == "text":
                    _docx_paragraph(word, payload, page_width)
                else:
                    _docx_table(word, payload, usable_cm)
                emitted += 1
            shapes = _shapes_for_page(page, boxes, page_width)
            if shapes:
                _emit_shapes(word, shapes, 1000 + index * 500)
            images = _images_for_page(page, doc, page_width, page.rect.height)
            if images:
                _emit_images(word, images, 5000 + index * 100)
            if index < doc.page_count - 1:
                word.add_page_break()

    if emitted == 0:
        raise ValueError(
            "这份 PDF 没有可提取的文字或表格（可能是扫描件），请改用 PNG/JPG 图片或 PPT 的整页图片模式"
        )

    out = out_dir / f"{src.stem}.docx"
    word.save(out)
    return out



# Word 里的位图（1.12.0）：照片、印章、二维码按页坐标锚定插入

def _image_bytes(doc, xref):
    """取出图片字节；带 SMask 的（透明印章最常见）用 Pillow 合并成带 alpha 的 PNG。"""
    if not xref:
        return None
    try:
        base = doc.extract_image(xref)
    except Exception:
        return None
    data = base.get("image")
    if not data:
        return None
    ext = (base.get("ext") or "png").lower()
    try:
        kind, value = doc.xref_get_key(xref, "SMask")
        if kind == "xref" and value and value != "0":
            import io

            from PIL import Image

            mask_xref = int(value.split()[0])
            mask = doc.extract_image(mask_xref)
            image = Image.open(io.BytesIO(data)).convert("RGB")
            alpha = Image.open(io.BytesIO(mask["image"])).convert("L")
            if alpha.size != image.size:
                alpha = alpha.resize(image.size)
            image.putalpha(alpha)
            buffer = io.BytesIO()
            image.save(buffer, format="PNG")
            data = buffer.getvalue()
            ext = "png"
    except Exception:
        pass
    return data



def _images_for_page(page, doc, page_width, page_height, limit: int = 40) -> list[dict]:
    try:
        infos = page.get_image_info(xrefs=True)
    except Exception:
        return []
    images = []
    seen = set()
    for info in infos:
        bbox = info.get("bbox")
        if not bbox:
            continue
        x0, y0, x1, y1 = bbox
        w, h = x1 - x0, y1 - y0
        if w < 4 or h < 4:
            continue
        xref = info.get("xref")
        key = (round(x0, 1), round(y0, 1), round(w, 1), round(h, 1), xref)
        if key in seen:
            continue
        seen.add(key)
        data = _image_bytes(doc, xref)
        if not data:
            continue
        behind = w * h > page_width * page_height * 0.35
        images.append({"x": x0, "y": y0, "w": w, "h": h, "data": data, "behind": behind})
        if len(images) >= limit:
            break
    return images


def _emit_images(word, images, start_id: int) -> None:
    from io import BytesIO

    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Emu, Pt

    paragraph = word.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)

    emu = 12700
    for index, image in enumerate(images):
        run = paragraph.add_run()
        try:
            run.add_picture(
                BytesIO(image["data"]),
                width=Emu(int(image["w"] * emu)),
                height=Emu(int(image["h"] * emu)),
            )
        except Exception:
            continue
        drawing = run._r.find(qn("w:drawing"))
        if drawing is None:
            continue
        inline = drawing.find(qn("wp:inline"))
        if inline is None:
            continue

        anchor = OxmlElement("wp:anchor")
        for name, value in (
            ("distT", "0"),
            ("distB", "0"),
            ("distL", "0"),
            ("distR", "0"),
            ("simplePos", "0"),
            ("relativeHeight", str(start_id + index)),
            ("behindDoc", "1" if image["behind"] else "0"),
            ("locked", "0"),
            ("layoutInCell", "1"),
            ("allowOverlap", "1"),
        ):
            anchor.set(name, value)

        simple = OxmlElement("wp:simplePos")
        simple.set("x", "0")
        simple.set("y", "0")
        anchor.append(simple)

        for tag, offset in (("positionH", image["x"]), ("positionV", image["y"])):
            position = OxmlElement("wp:" + tag)
            position.set("relativeFrom", "page")
            value = OxmlElement("wp:posOffset")
            value.text = str(int(offset * emu))
            position.append(value)
            anchor.append(position)

        wrap = OxmlElement("wp:wrapNone")
        inserted = False
        for child in list(inline):
            if child.tag == qn("wp:docPr") and not inserted:
                anchor.append(wrap)
                inserted = True
            anchor.append(child)
        if not inserted:
            anchor.append(wrap)
        drawing.replace(inline, anchor)


def _docx_paragraph(word, para: dict, page_width: float) -> None:
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt, RGBColor

    paragraph = word.add_paragraph()
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(2)
    fmt.space_after = Pt(3)
    fmt.line_spacing = 1.15

    lines = [line for line in para["text"].split("\n") if line.strip()]
    if not lines:
        lines = [para["text"]]
    run = paragraph.add_run(lines[0])
    for line in lines[1:]:
        run.add_break()
        run.add_text(line)

    size = float(para.get("size") or 10.5)
    if not 6.0 <= size <= 36.0:
        size = 10.5
    run.font.size = Pt(size)
    run.bold = bool(para.get("bold"))
    _apply_font(run, _docx_font(para.get("font") or ""))
    color = para.get("color")
    if isinstance(color, int) and 0 <= color <= 0xFFFFFE:
        run.font.color.rgb = RGBColor.from_string(f"{color:06X}")

    center = abs((para["left"] + para["right"]) / 2 - page_width / 2) < 8 and size >= 14
    if center:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER


def _docx_table(word, payload: dict, usable_cm: float) -> None:
    from docx.enum.table import WD_ALIGN_VERTICAL
    from docx.shared import Cm, Pt, RGBColor

    xs = payload["xs"]
    rows = payload["rows"]
    ncols = len(xs) - 1
    table = word.add_table(rows=len(rows), cols=ncols)
    table.style = "Table Grid"
    table.autofit = False
    _fix_table_layout(table)
    _set_table_borders(table)
    _set_cell_margins(table)

    scale = usable_cm / max(xs[-1] - xs[0], 1.0)
    for i in range(ncols):
        table.columns[i].width = Cm((xs[i + 1] - xs[i]) * scale)

    for r, cells in enumerate(rows):
        for item in cells:
            cell = table.cell(r, item["start"])
            if item["end"] - 1 > item["start"]:
                cell = cell.merge(table.cell(r, item["end"] - 1))
            cell.width = Cm((xs[item["end"]] - xs[item["start"]]) * scale)

            bg = item["bg"]
            dark = sum(bg) / 3 < 140
            if max(bg) - min(bg) > 6 or min(bg) < 250:
                _shade_cell(cell, bg)

            first = True
            for line in item["lines"]:
                paragraph = cell.paragraphs[0] if first else cell.add_paragraph()
                first = False
                paragraph.paragraph_format.space_before = Pt(1)
                paragraph.paragraph_format.space_after = Pt(1)
                run = paragraph.add_run(line["text"])
                run.font.size = Pt(max(6.0, min(line["size"], 30.0)))
                run.bold = line["bold"]
                _apply_font(run, _docx_font(line.get("font") or ""))
                if dark:
                    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                elif isinstance(line.get("color"), int) and 0 <= line["color"] <= 0xFFFFFE:
                    run.font.color.rgb = RGBColor.from_string(f"{line['color']:06X}")
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def _fix_table_layout(table) -> None:
    """固定列宽布局，否则 Word/WPS/LibreOffice 会把列平均分配。"""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    table._tbl.tblPr.append(layout)


def _set_table_borders(table, color: str = "D9D9D9", size: int = 4) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), str(size))
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)
        borders.append(element)
    table._tbl.tblPr.append(borders)


def _set_cell_margins(table, top: int = 15, left: int = 60) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    margins = OxmlElement("w:tblCellMar")
    for edge, value in (("top", top), ("left", left), ("bottom", top), ("right", left)):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:w"), str(value))
        element.set(qn("w:type"), "dxa")
        margins.append(element)
    table._tbl.tblPr.append(margins)


def _shade_cell(cell, rgb) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), "%02X%02X%02X" % rgb)
    tc_pr.append(shd)


# ---------------------------------------------------------------- Excel

NL = chr(10)


def _split_label_value(text: str):
    """合并单元格里同时有标签和金额（如「合计 19,742.50」）时拆成两格。"""
    if not text:
        return None
    match = re.search(r"^(.*?[^0-9.,\s])\s*([0-9][0-9,]*\.\d{2})$", text)
    if not match:
        return None
    label = match.group(1).strip()
    number = match.group(2).replace(",", "")
    if not label or len(label) > 8:
        return None
    try:
        return label, float(number)
    except ValueError:
        return None


def _cell_value(text: str):
    """能当数字的单元格转成数值，日期、编码等保持文本。"""
    value = (text or "").strip()
    if not value:
        return None
    cleaned = value.replace(",", "")
    if len(cleaned) > 1 and cleaned.startswith("0") and "." not in cleaned:
        return value
    try:
        number = float(cleaned)
    except ValueError:
        return value
    if "." in cleaned:
        return number
    try:
        return int(cleaned)
    except ValueError:
        return number


def to_xlsx(doc, src: Path, out_dir: Path) -> Path:
    import pdfplumber
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    workbook = Workbook()
    workbook.remove(workbook.active)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    with pdfplumber.open(str(src)) as pdf:
        pages = pdf.pages
        for index in range(doc.page_count):
            page = doc[index]
            plumber_page = pages[index] if index < len(pages) else None
            spans = _page_spans(page)
            sampler = _make_sampler(page)
            tables = _docx_tables(plumber_page, spans, sampler)
            boxes = [table["bbox"] for table in tables]

            for number, table in enumerate(tables, 1):
                xs = table["xs"]
                ncols = len(xs) - 1
                sheet = workbook.create_sheet("第%d页-表%d" % (index + 1, number))
                for r, cells in enumerate(table["rows"], 1):
                    for item in cells:
                        text = " ".join(line["text"] for line in item["lines"]).strip()
                        value = _cell_value(text)
                        target_cells = []
                        split = _split_label_value(text)
                        if split is not None:
                            label, number = split
                            target_cells.append((1, label, None))
                            target_cells.append((item["start"] + 1, number, "#,##0.00"))
                        else:
                            target_cells.append(
                                (
                                    item["start"] + 1,
                                    value,
                                    "#,##0.00" if isinstance(value, float) else None,
                                )
                            )
                        bg = item["bg"]
                        dark = sum(bg) / 3 < 140
                        for col_index, cell_value, number_format in target_cells:
                            cell = sheet.cell(row=r, column=col_index, value=cell_value)
                            cell.border = border
                            cell.alignment = Alignment(
                                vertical="center",
                                horizontal="center" if _display_width(text) <= 12 else "left",
                                wrap_text=True,
                            )
                            if number_format:
                                cell.number_format = number_format
                            if max(bg) - min(bg) > 6 or min(bg) < 250:
                                cell.fill = PatternFill("solid", fgColor="%02X%02X%02X" % bg)
                            cell.font = Font(
                                name="微软雅黑",
                                size=9,
                                bold=any(line["bold"] for line in item["lines"]),
                                color="FFFFFF" if dark else "333333",
                            )
                        if split is None and item["end"] > item["start"] + 1:
                            sheet.merge_cells(
                                start_row=r,
                                start_column=item["start"] + 1,
                                end_row=r,
                                end_column=item["end"],
                            )
                for c in range(ncols):
                    sheet.column_dimensions[get_column_letter(c + 1)].width = max(
                        8.0, min(40.0, (xs[c + 1] - xs[c]) / 7.2)
                    )
                sheet.freeze_panes = "A2"
                from openpyxl.worksheet.properties import PageSetupProperties

                sheet.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
                sheet.page_setup.fitToWidth = 1
                sheet.page_setup.fitToHeight = 0
                sheet.page_setup.orientation = "landscape" if ncols > 6 else "portrait"

            lines = []
            for para in _paragraphs(_page_rows(page, boxes)):
                lines.extend(piece.strip() for piece in para["text"].split(NL) if piece.strip())
            if lines:
                sheet = workbook.create_sheet("第%d页-文本" % (index + 1))
                for line in lines:
                    sheet.append([line])
                sheet.column_dimensions["A"].width = 64
                for row in sheet.iter_rows():
                    for cell in row:
                        cell.alignment = Alignment(wrap_text=True, vertical="top")

    if not workbook.sheetnames:
        raise ValueError("这份 PDF 没有可提取的表格或文字（可能是扫描件），请改用图片或 PPT 图片模式")

    out = out_dir / (src.stem + ".xlsx")
    workbook.save(out)
    return out


def _display_width(value: str) -> int:
    width = 0
    for char in value:
        width += 2 if ord(char) > 127 else 1
    return width


# ---------------------------------------------------------------- PPT

def _rgb(color):
    if color is None:
        return None
    values = [float(c) for c in color[:3]]
    if max(values) <= 1.0:
        values = [value * 255 for value in values]
    return tuple(int(max(0, min(255, round(value)))) for value in values)


def _paint_page(slide, page, skip_boxes=()) -> None:
    """把 PDF 的底色、色块、表格线与分隔线画成 pptx 形状；表格区域交给原生表格。"""
    from pptx.dml.color import RGBColor
    from pptx.util import Emu, Pt

    unit = 12700.0
    width_pt, height_pt = page.rect.width, page.rect.height
    sampler = _make_sampler(page)
    bg = _sample_bg(sampler, (2, 2, width_pt - 2, height_pt - 2))
    if min(bg) < 248:
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(bg[0], bg[1], bg[2])

    try:
        drawings = page.get_drawings()
    except Exception:
        drawings = []

    for drawing in drawings:
        rect = drawing.get("rect")
        if rect is None:
            continue
        if skip_boxes and _inside((rect.x0, rect.y0, rect.x1, rect.y1), skip_boxes, pad=2.0):
            continue
        fill_rgb = _rgb(drawing.get("fill"))
        line_rgb = _rgb(drawing.get("color"))
        line_width = drawing.get("width") or 1.0
        w, h = rect.width, rect.height
        if w * h > width_pt * height_pt * 0.8:
            continue
        if w < 0.8 and h < 0.8:
            continue
        if fill_rgb is None and line_rgb is not None and (h < 2.0 or w < 2.0):
            if w >= h:
                y = (rect.y0 + rect.y1) / 2
                connector = slide.shapes.add_connector(
                    1,
                    Emu(int(rect.x0 * unit)),
                    Emu(int(y * unit)),
                    Emu(int(rect.x1 * unit)),
                    Emu(int(y * unit)),
                )
            else:
                x = (rect.x0 + rect.x1) / 2
                connector = slide.shapes.add_connector(
                    1,
                    Emu(int(x * unit)),
                    Emu(int(rect.y0 * unit)),
                    Emu(int(x * unit)),
                    Emu(int(rect.y1 * unit)),
                )
            connector.line.color.rgb = RGBColor(*line_rgb)
            connector.line.width = Pt(max(0.5, min(line_width, 3.0)))
            continue

        shape = slide.shapes.add_shape(
            1,
            Emu(int(rect.x0 * unit)),
            Emu(int(rect.y0 * unit)),
            Emu(int(max(w, 0.5) * unit)),
            Emu(int(max(h, 0.5) * unit)),
        )
        if fill_rgb:
            shape.fill.solid()
            shape.fill.fore_color.rgb = RGBColor(*fill_rgb)
        else:
            shape.fill.background()
        if line_rgb:
            shape.line.color.rgb = RGBColor(*line_rgb)
            shape.line.width = Pt(max(0.4, min(line_width, 3.0)))
        else:
            shape.line.fill.background()
        try:
            shape.shadow.inherit = False
        except Exception:
            pass


def _add_table(slide, payload) -> bool:
    """把识别到的表格区域还原成原生 PowerPoint 表格（可编辑行列，而不是一堆线框形状）。"""
    from pptx.util import Emu

    xs = payload["xs"]
    rows = payload["rows"]
    if len(xs) < 2 or not rows:
        return False

    unit = 12700.0
    ncols = len(xs) - 1

    heights = []
    for cells in rows:
        tops = [item["bbox"][1] for item in cells]
        bottoms = [item["bbox"][3] for item in cells]
        heights.append(max((max(bottoms) - min(tops)) * unit, 12 * unit))

    top = min(item["bbox"][1] for cells in rows for item in cells)
    shape = slide.shapes.add_table(
        len(rows),
        ncols,
        Emu(int(xs[0] * unit)),
        Emu(int(top * unit)),
        Emu(int((xs[-1] - xs[0]) * unit)),
        Emu(int(sum(heights))),
    )
    table = shape.table

    for index in range(ncols):
        table.columns[index].width = Emu(int((xs[index + 1] - xs[index]) * unit))
    for index, height in enumerate(heights):
        table.rows[index].height = Emu(int(height))

    for r, cells in enumerate(rows):
        for item in cells:
            cell = table.cell(r, item["start"])
            if item["end"] - 1 > item["start"]:
                cell.merge(table.cell(r, item["end"] - 1))
            _fill_cell(cell, item)
    return True


def _fill_cell(cell, item) -> None:
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Emu, Pt

    bg = item["bg"]
    cell.fill.solid()
    cell.fill.fore_color.rgb = RGBColor(bg[0], bg[1], bg[2])
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Emu(45720)
    cell.margin_right = Emu(45720)
    cell.margin_top = Emu(18288)
    cell.margin_bottom = Emu(18288)

    frame = cell.text_frame
    frame.word_wrap = True
    dark = sum(bg) / 3 < 140
    for index, line in enumerate(item["lines"]):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.alignment = PP_ALIGN.CENTER
        run = paragraph.add_run()
        run.text = line["text"]
        run.font.size = Pt(max(6.0, min(line["size"], 28.0)))
        run.font.bold = bool(line["bold"])
        run.font.name = SANS_FONT
        color = line.get("color")
        if dark:
            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        elif isinstance(color, int) and 0 <= color <= 0xFFFFFE:
            run.font.color.rgb = RGBColor((color >> 16) & 0xFF, (color >> 8) & 0xFF, color & 0xFF)


def to_pptx(doc, src: Path, out_dir: Path, dpi: int, mode: str = "auto") -> Path:
    import pdfplumber
    from pptx import Presentation
    from pptx.util import Emu

    mode = (mode or "auto").lower()
    if mode not in ("auto", "text", "image"):
        mode = "auto"

    prs = Presentation()
    first = doc[0].rect
    prs.slide_width = Emu(int(first.width * 12700))
    prs.slide_height = Emu(int(first.height * 12700))
    blank = prs.slide_layouts[6]

    tmp = Path(tempfile.mkdtemp(prefix="pdf2ppt-"))
    try:
        with pdfplumber.open(str(src)) as pdf:
            pages = pdf.pages
            for index in range(doc.page_count):
                page = doc[index]
                plumber_page = pages[index] if index < len(pages) else None
                spans = _page_spans(page)
                sampler = _make_sampler(page)
                tables = _docx_tables(plumber_page, spans, sampler)
                boxes = [table["bbox"] for table in tables]
                rows = [row for row in _page_rows(page, boxes) if not _is_noise(row["text"])]
                chars = sum(len(row["text"]) for row in rows)

                use_text = mode == "text" or (mode == "auto" and (chars >= 20 or tables))
                slide = prs.slides.add_slide(blank)
                if mode == "image" or not use_text:
                    _paint_page(slide, page)
                    _image_slide(prs, slide, page, dpi, tmp, index + 1)
                    continue

                _paint_page(slide, page, boxes)
                for table in tables:
                    _add_table(slide, table)
                if rows:
                    _text_slide(slide, rows)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    out = out_dir / (src.stem + ".pptx")
    prs.save(out)
    return out


def _text_slide(slide, rows) -> None:
    from pptx.dml.color import RGBColor
    from pptx.util import Emu, Pt

    unit = 12700.0
    for row in rows:
        for part in row["parts"]:
            text = part["text"].strip()
            if not text or text in NOISE_TEXT:
                continue
            size = float(part.get("size") or 12.0)
            size = max(6.0, min(size, 60.0))
            width_pt = max(part["right"] - part["left"], len(text) * size * 0.62, 12.0)
            box = slide.shapes.add_textbox(
                Emu(int(part["left"] * unit)),
                Emu(int(max(row["top"] - size * 0.15, 0) * unit)),
                Emu(int((width_pt + 4) * unit)),
                Emu(int(size * 1.45 * unit)),
            )
            frame = box.text_frame
            frame.word_wrap = False
            frame.margin_left = 0
            frame.margin_right = 0
            frame.margin_top = 0
            frame.margin_bottom = 0
            para = frame.paragraphs[0]
            run = para.add_run()
            run.text = text
            run.font.size = Pt(size)
            run.font.bold = bool(part.get("bold"))
            color = part.get("color")
            if isinstance(color, int) and 0 <= color <= 0xFFFFFF:
                run.font.color.rgb = RGBColor(
                    (color >> 16) & 0xFF, (color >> 8) & 0xFF, color & 0xFF
                )


def _image_slide(prs, slide, page, dpi: int, tmp: Path, index: int) -> None:
    from pptx.util import Emu

    pix = page.get_pixmap(dpi=dpi, alpha=False)
    img_path = tmp / ("p%d.png" % index)
    pix.save(str(img_path))
    scale = min(prs.slide_width / pix.width, prs.slide_height / pix.height)
    width = int(pix.width * scale)
    height = int(pix.height * scale)
    left = int((prs.slide_width - width) / 2)
    top = int((prs.slide_height - height) / 2)
    slide.shapes.add_picture(str(img_path), Emu(left), Emu(top), Emu(width), Emu(height))
