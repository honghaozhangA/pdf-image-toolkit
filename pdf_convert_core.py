"""PDF → DOCX 版式锁定引擎（PDF-EXTENSION-SPEC.md §5）。

核心思路是「版式搬运」而不是「版式重建」：把 PDF 里每个字符块的坐标原样搬到
Word 的绝对定位坐标系里（1pt = 20 twip），因此不存在重排带来的失真。
代价是 Word 里改字不会自动换行——这是设计取舍，写在 README 里。

分层约束：本模块不 import tkinter，可被 CLI 直接调用。
"""
from __future__ import annotations

import json
import os
import time
from dataclasses import dataclass

import fitz
from docx import Document
from docx.oxml.ns import qn

import docx_layout as dl
from font_map import clean_font_name, looks_bold, looks_italic, map_font, measure_text
from pdf_probe import probe_pdf

__all__ = ["ConvertOptions", "ScannedPDFError", "ConversionCancelled", "convert_pdf_to_docx"]

# 判定「整页背景」的面积比例
_BACKGROUND_RATIO = 0.60
# 矢量簇聚类容差（pt）
_CLUSTER_GAP = 4.0
# 路径数达到此值视为图章/公章，压在文字之上
_SEAL_PATH_HINT = 30


class ScannedPDFError(RuntimeError):
    """整份 PDF 都是扫描件（无文字层），需要先 OCR。"""

    def __init__(self, message: str, probe=None):
        super().__init__(message)
        self.probe = probe


class ConversionCancelled(RuntimeError):
    pass


@dataclass
class ConvertOptions:
    raster_dpi: int = 300           # 矢量光栅化 DPI，300 保证打印不糊
    tables_as_real: bool = True     # 有清晰网格时生成真表格
    merge_spans: bool = True        # 合并同基线的同样式 span，避免段落爆炸
    max_spans_per_page: int = 5000  # 超过则整页光栅化（防止 docx 打开极慢）
    allow_scanned: bool = False     # 整份扫描件是否仍输出（默认拦下，提示先 OCR）
    password: str | None = None
    page_range: tuple[int, int] | None = None  # 0-based, 左闭右开


@dataclass
class _Span:
    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    font: str
    size: float
    color: tuple[int, int, int] | None
    bold: bool
    italic: bool
    rotated: bool

    @property
    def width(self) -> float:
        return max(0.0, self.x1 - self.x0)

    @property
    def height(self) -> float:
        return max(0.0, self.y1 - self.y0)

    @property
    def center(self) -> tuple[float, float]:
        return ((self.x0 + self.x1) / 2, (self.y0 + self.y1) / 2)


# --------------------------------------------------------------------------
# 基础工具
# --------------------------------------------------------------------------
def _srgb_to_rgb(value: int) -> tuple[int, int, int]:
    if not value:
        return (0, 0, 0)
    return ((value >> 16) & 255, (value >> 8) & 255, value & 255)


def _raster(page: fitz.Page, rect: fitz.Rect, dpi: int, alpha: bool = True) -> bytes | None:
    """按区域光栅化，返回 PNG 字节。alpha=True 保留透明通道（公章不糊白底）。"""
    clip = fitz.Rect(rect) & page.rect
    if clip.is_empty or clip.width < 0.4 or clip.height < 0.4:
        return None
    try:
        pix = page.get_pixmap(clip=clip, dpi=int(dpi), alpha=alpha)
    except Exception:
        return None
    if pix.width < 1 or pix.height < 1:
        return None
    try:
        return pix.tobytes("png")
    except Exception:
        return None


def _is_white(color) -> bool:
    if not color:
        return False
    try:
        values = [float(c) for c in color]
    except (TypeError, ValueError):
        return False
    if len(values) >= 3:
        return all(v >= 0.93 for v in values[:3])
    return bool(values) and values[0] >= 0.93


def _cluster(boxes: list[fitz.Rect], gap: float = _CLUSTER_GAP, limit: int = 600):
    """把彼此接近的矢量路径聚成一簇。返回 [(bbox, path_count), ...]。"""
    if not boxes:
        return []
    if len(boxes) > limit:
        union = fitz.Rect(boxes[0])
        for r in boxes[1:]:
            union |= r
        return [(union, len(boxes))]

    pad = (-gap, -gap, gap, gap)
    pending: list[list] = [[fitz.Rect(r), 1] for r in boxes]
    merged = True
    while merged and len(pending) > 1:
        merged = False
        out: list[list] = []
        for rect, count in pending:
            for item in out:
                if (rect + pad).intersects(item[0] + pad):
                    item[0] |= rect
                    item[1] += count
                    merged = True
                    break
            else:
                out.append([rect, count])
        pending = out
    return [(item[0], int(item[1])) for item in pending]


def _extract_spans(page: fitz.Page) -> list[_Span]:
    spans: list[_Span] = []
    data = page.get_text("dict")
    for block in data.get("blocks", []):
        if block.get("type", 0) != 0:
            continue
        for line in block.get("lines", []):
            direction = line.get("dir", (1, 0))
            rotated = abs(direction[0] - 1.0) > 0.02 or abs(direction[1]) > 0.02
            for raw in line.get("spans", []):
                text = raw.get("text", "")
                if not text.strip():
                    continue
                x0, y0, x1, y1 = raw.get("bbox", (0, 0, 0, 0))
                if y1 - y0 < 0.3 or x1 - x0 < 0.3:
                    continue
                font = raw.get("font", "") or ""
                spans.append(
                    _Span(
                        text=text,
                        x0=x0,
                        y0=y0,
                        x1=x1,
                        y1=y1,
                        font=font,
                        size=float(raw.get("size", 10.0) or 10.0),
                        color=_srgb_to_rgb(raw.get("color", 0)),
                        bold=looks_bold(font),
                        italic=looks_italic(font),
                        rotated=rotated,
                    )
                )
    return spans


def _merge_spans(spans: list[_Span]) -> list[_Span]:
    """把同一基线、同样式、间距极小的相邻 span 合成一段。

    不合并会让每个词变成一个绝对定位段落，段落数爆炸、docx 打开变慢。
    """
    if not spans:
        return []
    ordered = sorted(spans, key=lambda s: (round(s.y0, 1), s.x0))
    out: list[_Span] = []
    for span in ordered:
        prev = out[-1] if out else None
        if (
            prev is not None
            and abs(prev.y0 - span.y0) < 0.8
            and abs(prev.y1 - span.y1) < 0.8
            and prev.font == span.font
            and abs(prev.size - span.size) < 0.15
            and prev.color == span.color
            and prev.bold == span.bold
            and prev.italic == span.italic
            and 0.0 <= span.x0 - prev.x1 <= 2.0
        ):
            gap = span.x0 - prev.x1
            if gap > 0.25 * max(span.size, 1.0) and not prev.text.endswith(" "):
                prev.text += " "
            prev.text += span.text
            prev.x1 = span.x1
            prev.y1 = max(prev.y1, span.y1)
            prev.y0 = min(prev.y0, span.y0)
        else:
            out.append(span)
    return out


# --------------------------------------------------------------------------
# 表格
# --------------------------------------------------------------------------
def _table_grid(table, spans: list[_Span]):
    """把识别到的表转成 (rows_text, col_widths, row_heights, ok)。

    单元格文本不取 table.extract()，而是从已提取的 span 里按坐标收集——
    保证「Word 里看到的字」与「PDF 里显示的字」完全一致。
    """
    try:
        n_cols = int(table.col_count)
        n_rows = int(table.row_count)
    except Exception:
        return None

    if n_cols <= 0 or n_rows <= 0:
        return None

    grid_rects: list[list[fitz.Rect]] = []
    ok = True
    for row in table.rows:
        cells = [fitz.Rect(c) for c in row.cells if c]
        if len(cells) != n_cols:
            ok = False
            break
        grid_rects.append(cells)

    if not ok or not grid_rects:
        return None

    col_widths = [0.0] * n_cols
    for cells in grid_rects:
        for idx, cell in enumerate(cells):
            col_widths[idx] = max(col_widths[idx], cell.width)

    row_heights = [max(c.y1 for c in cells) - min(c.y0 for c in cells) for cells in grid_rects]

    rows_text: list[list[str]] = []
    left_pads: list[float] = []
    top_pads: list[float] = []
    for cells in grid_rects:
        row_values = []
        for cell in cells:
            picked = [
                s
                for s in spans
                if not s.rotated and cell.x0 - 1 <= s.center[0] <= cell.x1 + 1 and cell.y0 - 1 <= s.center[1] <= cell.y1 + 1
            ]
            picked.sort(key=lambda s: (round(s.y0, 1), s.x0))
            row_values.append(" ".join(s.text.strip() for s in picked).strip())
            if picked:
                left = min(s.x0 for s in picked) - cell.x0
                top = min(s.y0 for s in picked) - cell.y0
                if -1.0 <= left <= 24.0:
                    left_pads.append(left)
                if -1.0 <= top <= 24.0:
                    top_pads.append(top)
        rows_text.append(row_values)

    if any(w <= 0.5 for w in col_widths):
        return None

    # 单元格内边距按实际文字的偏移量还原，避免文字贴着边框
    pad_left = _median(left_pads) if left_pads else 2.0
    pad_top = _median(top_pads) if top_pads else 1.0
    return rows_text, col_widths, row_heights, (pad_left, pad_top)


def _median(values: list[float]) -> float:
    ordered = sorted(values)
    if not ordered:
        return 0.0
    mid = len(ordered) // 2
    if len(ordered) % 2:
        return float(ordered[mid])
    return float((ordered[mid - 1] + ordered[mid]) / 2)


def _detect_tables(page: fitz.Page):
    try:
        finder = page.find_tables()
    except Exception:
        return []
    tables = []
    for table in getattr(finder, "tables", []) or []:
        bbox = getattr(table, "bbox", None)
        if bbox is None:
            continue
        tables.append((table, fitz.Rect(bbox)))
    return tables


# --------------------------------------------------------------------------
# 主转换
# --------------------------------------------------------------------------
def convert_pdf_to_docx(
    pdf_path: str,
    docx_path: str | None = None,
    options: ConvertOptions | None = None,
    progress=None,
    cancel_flag=None,
) -> dict:
    """把 PDF 转成版式锁定的 DOCX，返回转换报告（同时写入同名 .report.json）。

    progress 回调：progress(page_no, page_count, message)
    cancel_flag 回调：返回 True 时中止（已写出的半成品会被删除）
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError(f"找不到 PDF：{pdf_path}")

    opts = options or ConvertOptions()
    started = time.perf_counter()

    probe = probe_pdf(pdf_path, password=opts.password)
    if probe.scanned and not opts.allow_scanned:
        raise ScannedPDFError(
            f"「{os.path.basename(pdf_path)}」没有文字层（{probe.describe()}）。\n"
            "请先到「扫描件 OCR」把文字抽出来，或勾选「仍按整页图片输出」。",
            probe=probe,
        )

    src = fitz.open(pdf_path)
    if src.needs_pass:
        if not opts.password or not src.authenticate(opts.password):
            src.close()
            raise RuntimeError("PDF 已加密，请提供正确密码。")

    total = len(src)
    first, last = 0, total
    if opts.page_range:
        first = max(0, int(opts.page_range[0]))
        last = min(total, int(opts.page_range[1]))
    page_indexes = list(range(first, last))
    if not page_indexes:
        src.close()
        raise ValueError("页范围为空。")

    if docx_path is None:
        docx_path = os.path.splitext(pdf_path)[0] + ".docx"

    report = {
        "source": os.path.abspath(pdf_path),
        "output": os.path.abspath(docx_path),
        "page_count": len(page_indexes),
        "source_page_count": total,
        "span_count": 0,
        "frame_count": 0,
        "font_substitutions": {},
        "rasterized_regions": 0,
        "images": 0,
        "tables": 0,
        "table_fallbacks": 0,
        "scanned_pages": [],
        "failed_pages": [],
        "notes": [],
        "elapsed_ms": 0,
        "probe": {
            "kind": probe.kind,
            "pages": probe.pages,
            "sampled": probe.sampled,
            "chars": probe.chars,
            "describe": probe.describe(),
        },
    }

    doc = Document()
    # 默认模板自带一个空段落，删掉以免出现在第一节页首
    body = doc.element.body
    for paragraph in list(body.findall(qn("w:p"))):
        body.remove(paragraph)

    dl.setup_page_section(doc.sections[0], src[page_indexes[0]].rect.width, src[page_indexes[0]].rect.height)

    for seq, pno in enumerate(page_indexes):
        if cancel_flag and cancel_flag():
            src.close()
            if os.path.isfile(docx_path):
                try:
                    os.remove(docx_path)
                except OSError:
                    pass
            raise ConversionCancelled("转换已取消")

        page = src[pno]
        page_rect = page.rect
        try:
            if seq == 0:
                dl.setup_page_section(doc.sections[0], page_rect.width, page_rect.height)
            else:
                dl.new_page_section(doc, page_rect.width, page_rect.height)

            _convert_page(doc, page, opts, report)
        except Exception as exc:  # 单页失败不中断整份文档
            report["failed_pages"].append({"page": pno + 1, "error": f"{type(exc).__name__}: {exc}"})

        if progress:
            progress(seq + 1, len(page_indexes), f"第 {pno + 1} 页：{report['frame_count']} 个文本框")

    src.close()
    doc.save(docx_path)
    report["elapsed_ms"] = int((time.perf_counter() - started) * 1000)

    # 结构自检：能被重新打开、节数=页数
    try:
        check = Document(docx_path)
        if len(check.sections) != len(page_indexes):
            report["notes"].append(
                f"节数 {len(check.sections)} 与页数 {len(page_indexes)} 不一致，打开后请留意分页"
            )
    except Exception as exc:
        report["notes"].append(f"输出文件自检失败：{exc}")

    _write_report(report, docx_path)
    return report


def _write_report(report: dict, docx_path: str) -> None:
    report_path = os.path.splitext(docx_path)[0] + ".report.json"
    try:
        with open(report_path, "w", encoding="utf-8") as fh:
            json.dump(report, fh, ensure_ascii=False, indent=2)
        report["report_path"] = report_path
    except OSError as exc:
        report["notes"].append(f"报告写入失败：{exc}")


def _convert_page(doc, page: fitz.Page, opts: ConvertOptions, report: dict) -> None:
    page_rect = page.rect
    page_area = abs(page_rect.get_area()) or 1.0
    spans = _extract_spans(page)
    report["span_count"] += len(spans)

    # 扫描页（整页一张图）只落图，不做文字处理
    if not spans and page.get_image_info():
        report["scanned_pages"].append(page.number + 1)

    if len(spans) > opts.max_spans_per_page:
        png = _raster(page, page_rect, opts.raster_dpi, alpha=False)
        if png:
            dl.add_anchored_picture(doc, png, (0, 0, page_rect.width, page_rect.height), name="PageRaster")
            report["rasterized_regions"] += 1
            report["notes"].append(f"第 {page.number + 1} 页文本块过多，已整页光栅化")
        return

    if opts.merge_spans:
        spans = _merge_spans(spans)

    # 1) 表格：先落表格，表内文字不再重复落文本框
    table_zones: list[fitz.Rect] = []
    tables = _detect_tables(page) if opts.tables_as_real else []
    for table, bbox in tables:
        table_zones.append(bbox)
        grid = _table_grid(table, spans)
        if grid is None:
            report["table_fallbacks"] += 1
            report["notes"].append(f"第 {page.number + 1} 页有合并单元格，该表按文本块落位")
            continue
        rows_text, col_widths, row_heights, cell_pad = grid
        font = _dominant_font(spans, bbox)
        dl.add_floating_table(
            doc,
            rows_text,
            (bbox.x0, bbox.y0, bbox.x1, bbox.y1),
            col_widths=col_widths,
            row_heights=row_heights,
            font_latin=font[0],
            font_east_asia=font[1],
            size_pt=font[2],
            bordered=True,
            cell_pad=cell_pad,
        )
        report["tables"] += 1

    def hit(rect: fitz.Rect, zones: list[fitz.Rect], slack: float = 2.0) -> bool:
        cx = (rect.x0 + rect.x1) / 2
        cy = (rect.y0 + rect.y1) / 2
        for zone in zones:
            if zone.x0 - slack <= cx <= zone.x1 + slack and zone.y0 - slack <= cy <= zone.y1 + slack:
                return True
        return False

    # 矢量簇要先算出来：印章区内的文字已含在图里，再落一遍会重影
    clusters = _vector_clusters(page, table_zones, page_area)
    stamp_zones = [box for box, count in clusters if _is_stamp(box, count, spans, page_area)]
    if stamp_zones:
        report["notes"].append(f"第 {page.number + 1} 页识别到 {len(stamp_zones)} 处印章/图章，按图片保留")

    # 2) 文本：旋转文字 v1 降级为图片块
    rotated_boxes: list[fitz.Rect] = []
    for span in spans:
        rect = fitz.Rect(span.x0, span.y0, span.x1, span.y1)
        if hit(rect, table_zones) or hit(rect, stamp_zones):
            continue
        if span.rotated:
            rotated_boxes.append(rect)
            continue

        latin, east = map_font(span.font)
        raw_name = clean_font_name(span.font) or "(未命名)"
        entry = report["font_substitutions"].setdefault(
            raw_name, {"mapped": f"{latin} / {east}", "pages": []}
        )
        if page.number + 1 not in entry["pages"]:
            entry["pages"].append(page.number + 1)

        # 框宽：PDF 的 span 宽通常含 kerning，Word 按目标字体排字会更宽，
        # 只给 span 宽（+0.2pt）必然折行。取两者较大值，再加一点余量。
        line_text = span.text.rstrip() or span.text
        span_w = max(1.0, span.x1 - span.x0)
        measured = measure_text(line_text, latin, east, span.size)
        need_w = max(span_w, measured or 0.0)
        pad = max(1.5, span.size * 0.18)
        limit = page_rect.width - span.x0

        # 宽度不能无上限地放：右边可能就贴着别的内容，放太宽会视觉重叠。
        # 允许比原行宽出 6pt 或 6%，还不够就略微缩字号把这一行塞回去
        # （宁可字号小 3%，也不要折成两行或压住邻居）。
        max_w = min(limit, span_w + max(6.0, span_w * 0.06))
        size_pt = span.size
        if need_w + pad <= max_w:
            frame_w = need_w + pad
        else:
            frame_w = max_w
            ratio = frame_w / (need_w + pad)
            size_pt = max(span.size * 0.9, span.size * ratio)
            if size_pt < span.size - 0.15:
                report["notes"].append(
                    f"第 {page.number + 1} 页有 {span.size:.1f}pt 的行按 6pt 余量放不下，"
                    f"已缩到 {size_pt:.1f}pt 以免折行"
                )
            resized = measure_text(line_text, latin, east, size_pt)
            if resized and resized + 1.0 > frame_w:
                report["notes"].append(f"第 {page.number + 1} 页有一行贴到页面右边缘，Word 里可能折行")

        dl.add_frame_text(
            doc,
            line_text,
            (span.x0, span.y0, span.x0 + frame_w, span.y1),
            font_latin=latin,
            font_east_asia=east,
            size_pt=size_pt,
            bold=span.bold,
            italic=span.italic,
            color=span.color,
            line_spacing=1.0,
            width_pad_pt=0.0,
        )
        report["frame_count"] += 1

    graphics_para = None  # 延迟创建：只有真的需要放图时才建

    def ensure_para():
        nonlocal graphics_para
        if graphics_para is None:
            graphics_para = dl.graphics_paragraph(doc)
        return graphics_para

    # 3) 矢量簇（公章 / 表格线 / 底色块）
    _place_vectors(page, doc, opts, report, clusters, stamp_zones, ensure_para)

    # 4) 位图
    _place_images(page, doc, opts, report, table_zones, ensure_para)

    # 5) 旋转文字：光栅化兜底
    for rect in rotated_boxes:
        png = _raster(page, rect, opts.raster_dpi, alpha=True)
        if png:
            dl.add_anchored_picture(
                doc,
                png,
                (rect.x0, rect.y0, rect.x1, rect.y1),
                paragraph=ensure_para(),
                name="RotatedText",
            )
            report["rasterized_regions"] += 1
            report["notes"].append(f"第 {page.number + 1} 页有旋转文字，已按图片保留")


def _dominant_font(spans: list[_Span], bbox: fitz.Rect):
    """区域内出现最多的字体与字号，用于表格单元格。"""
    picked = [s for s in spans if bbox.x0 <= s.center[0] <= bbox.x1 and bbox.y0 <= s.center[1] <= bbox.y1]
    if not picked:
        return ("Arial", "宋体", 9.0)
    counter: dict[str, int] = {}
    for s in picked:
        counter[s.font] = counter.get(s.font, 0) + 1
    font_name = max(counter, key=counter.get)
    sizes = sorted(s.size for s in picked)
    size = sizes[len(sizes) // 2]
    latin, east = map_font(font_name)
    return (latin, east, max(5.0, float(size)))


def _is_colored(color) -> bool:
    """颜色是否明显不是黑/灰（公章常见红、蓝）。"""
    if not color:
        return False
    try:
        rgb = [int(c) for c in color[:3]]
    except (TypeError, ValueError):
        return False
    if len(rgb) < 3:
        return False
    return max(rgb) - min(rgb) >= 40


def _is_stamp(box: fitz.Rect, path_count: int, spans: list[_Span], page_area: float) -> bool:
    """判断这一簇矢量是不是印章/图章。

    印章内的文字已被光栅进图里，若再落一遍文字就会重影，因此必须识别出来。
    判据：路径多（复杂图形）或 区域不大且其中文字带明显颜色（红/蓝章）。
    """
    if abs(box.get_area()) < 60 or abs(box.get_area()) / page_area > 0.25:
        return False
    if path_count >= _SEAL_PATH_HINT:
        return True
    inside = [
        s for s in spans if box.x0 <= s.center[0] <= box.x1 and box.y0 <= s.center[1] <= box.y1
    ]
    if not inside:
        return False
    colored = sum(1 for s in inside if _is_colored(s.color))
    return colored >= max(1, len(inside) * 0.5)


def _vector_clusters(page: fitz.Page, table_zones: list[fitz.Rect], page_area: float):
    """收集需要光栅化的矢量路径，按邻近程度聚簇。返回 [(bbox, path_count), ...]。"""
    boxes: list[fitz.Rect] = []
    for drawing in page.get_drawings():
        rect = drawing.get("rect")
        if rect is None:
            continue
        box = fitz.Rect(rect)
        if box.is_empty or (box.width < 0.3 and box.height < 0.3):
            continue
        # 表格区域的线条由 Word 表格自己画，重复光栅化会出双线
        if any(zone.contains(box) for zone in table_zones):
            continue
        # 白底整页矩形无意义（Word 页面本来就是白的）
        if abs(box.get_area()) / page_area > _BACKGROUND_RATIO and _is_white(drawing.get("fill")):
            continue
        boxes.append(box)
    return _cluster(boxes)


def _place_vectors(page, doc, opts, report, clusters, stamp_zones, ensure_para) -> None:
    stamp_keys = {
        (round(z.x0, 2), round(z.y0, 2), round(z.x1, 2), round(z.y1, 2)) for z in stamp_zones
    }
    page_area = abs(page.rect.get_area()) or 1.0

    for bbox, path_count in clusters:
        key = (round(bbox.x0, 2), round(bbox.y0, 2), round(bbox.x1, 2), round(bbox.y1, 2))
        is_stamp = key in stamp_keys
        is_background = abs(bbox.get_area()) / page_area > _BACKGROUND_RATIO
        dpi = 150 if is_background else opts.raster_dpi
        png = _raster(page, bbox, dpi, alpha=True)
        if not png:
            continue
        # 印章压在文字上，其余（线条/底纹/框）垫在文字下
        behind = not is_stamp
        dl.add_anchored_picture(
            doc,
            png,
            (bbox.x0, bbox.y0, bbox.x1, bbox.y1),
            paragraph=ensure_para(),
            behind=behind,
            z=0 if behind else 10,
            name="Stamp" if is_stamp else "Vector",
        )
        report["rasterized_regions"] += 1


def _place_images(page, doc, opts, report, table_zones, ensure_para) -> None:
    doc_ref = page.parent
    try:
        images = page.get_images(full=True)
    except Exception:
        return

    smask_ids = {img[1] for img in images if len(img) > 1 and img[1]}
    seen: set[tuple] = set()

    for img in images:
        xref = img[0]
        if xref in smask_ids:
            continue  # 透明蒙版不是独立图
        has_alpha = bool(img[1]) if len(img) > 1 else False

        try:
            info = doc_ref.extract_image(xref)
        except Exception:
            continue
        stream = info.get("image")
        ext = (info.get("ext") or "").lower()
        if not stream:
            continue
        if ext not in ("png", "jpg", "jpeg", "gif", "bmp", "tif", "tiff"):
            try:
                pix = fitz.Pixmap(doc_ref, xref)
                stream = pix.tobytes("png")
            except Exception:
                continue

        try:
            rects = page.get_image_rects(xref)
        except Exception:
            rects = []
        for rect in rects:
            box = fitz.Rect(rect)
            key = (xref, round(box.x0, 1), round(box.y0, 1), round(box.x1, 1), round(box.y1, 1))
            if key in seen:
                continue
            seen.add(key)
            if box.is_empty or box.width < 2 or box.height < 2:
                continue
            if not box.intersects(page.rect):
                continue
            if any(z.contains(box) for z in table_zones):
                continue  # 表内图标交由表格结构表达
            dl.add_anchored_picture(
                doc,
                stream,
                (box.x0, box.y0, box.x1, box.y1),
                paragraph=ensure_para(),
                behind=not has_alpha,  # 带透明通道的多为印章/签名，压在上层
                z=-10 if not has_alpha else 20,
                name="Image",
            )
            report["images"] += 1


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------
def _main(argv=None) -> int:
    import argparse

    parser = argparse.ArgumentParser(description="PDF → DOCX（版式锁定）")
    parser.add_argument("inputs", nargs="+", help="PDF 文件或目录")
    parser.add_argument("-o", "--out-dir", default=None, help="输出目录，默认与源文件同目录")
    parser.add_argument("--dpi", type=int, default=300, help="矢量光栅化 DPI，默认 300")
    parser.add_argument("--no-tables", action="store_true", help="不生成真表格，全部按文本块落位")
    parser.add_argument("--allow-scanned", action="store_true", help="扫描件也输出（整页图片）")
    parser.add_argument("--password", default=None)
    args = parser.parse_args(argv)

    targets: list[str] = []
    for item in args.inputs:
        if os.path.isdir(item):
            targets.extend(
                os.path.join(item, name)
                for name in sorted(os.listdir(item))
                if name.lower().endswith(".pdf")
            )
        else:
            targets.append(item)

    opts = ConvertOptions(
        raster_dpi=args.dpi,
        tables_as_real=not args.no_tables,
        allow_scanned=args.allow_scanned,
        password=args.password,
    )
    for path in targets:
        out_dir = args.out_dir or os.path.dirname(os.path.abspath(path))
        os.makedirs(out_dir, exist_ok=True)
        out_path = os.path.join(out_dir, os.path.splitext(os.path.basename(path))[0] + ".docx")
        try:
            rpt = convert_pdf_to_docx(
                path,
                out_path,
                opts,
                progress=lambda i, n, msg: print(f"  [{i}/{n}] {msg}", flush=True),
            )
            print(
                f"OK {os.path.basename(out_path)}  页={rpt['page_count']} 文本框={rpt['frame_count']} "
                f"表格={rpt['tables']} 光栅={rpt['rasterized_regions']} 用时={rpt['elapsed_ms']}ms"
            )
        except ScannedPDFError as exc:
            print(f"SKIP {os.path.basename(path)}：{exc}")
        except Exception as exc:
            print(f"FAIL {os.path.basename(path)}：{type(exc).__name__}: {exc}")
    return 0


if __name__ == "__main__":
    raise SystemExit(_main())
