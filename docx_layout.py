"""docx XML 底层封装：坐标换算（唯一真相来源）+ framePr 段落框架 + 绝对定位图片 + 浮动表格。

设计依据见 PDF-EXTENSION-SPEC.md：
- pt → twip / EMU 的所有换算只允许走本模块（各模块自行换算 = 版式漂移）。
- python-docx 不原生支持 framePr / wp:anchor / tblpPr，全部用 lxml 直接操作，
  且**子元素顺序必须符合 OOXML schema**，否则 Word 会提示「文件已损坏」。
"""
from __future__ import annotations

import io
import itertools
from typing import Iterable, Sequence

from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor, Twips

__all__ = [
    "TWIPS_PER_PT",
    "EMU_PER_PT",
    "to_twip",
    "to_emu",
    "convert",
    "setup_page_section",
    "new_page_section",
    "add_frame_text",
    "add_anchored_picture",
    "add_floating_table",
    "set_cell_borderless",
    "graphics_paragraph",
]

TWIPS_PER_PT = 20
EMU_PER_PT = 12700

# OOXML: w:pPr 子元素顺序中排在 w:framePr 之后的标签
_PPR_AFTER_FRAME = (
    "w:widowControl",
    "w:numPr",
    "w:suppressLineNumbers",
    "w:pBdr",
    "w:shd",
    "w:tabs",
    "w:suppressAutoHyphens",
    "w:kinsoku",
    "w:wordWrap",
    "w:overflowPunct",
    "w:topLinePunct",
    "w:autoSpaceDE",
    "w:autoSpaceDN",
    "w:bidi",
    "w:adjustRightInd",
    "w:snapToGrid",
    "w:spacing",
    "w:ind",
    "w:contextualSpacing",
    "w:mirrorIndents",
    "w:suppressOverlap",
    "w:jc",
    "w:textDirection",
    "w:textAlignment",
    "w:textboxTightWrap",
    "w:outlineLvl",
    "w:divId",
    "w:cnfStyle",
    "w:rPr",
    "w:sectPr",
    "w:pPrChange",
)

# w:tblPr 中排在 w:tblpPr 之后的标签
_TBLPR_AFTER_POS = (
    "w:tblOverlap",
    "w:bidiVisual",
    "w:tblStyleRowBandSize",
    "w:tblStyleColBandSize",
    "w:tblW",
    "w:jc",
    "w:tblCellSpacing",
    "w:tblInd",
    "w:tblBorders",
    "w:shd",
    "w:tblLayout",
    "w:tblCellMar",
    "w:tblLook",
    "w:tblCaption",
    "w:tblDescription",
)

_SHAPE_SEQ = itertools.count(1000)


# --------------------------------------------------------------------------
# 坐标换算：唯一入口
# --------------------------------------------------------------------------
def to_twip(pt: float) -> int:
    """pt → twip（1pt = 20 twip，四舍五入到整数）。"""
    return int(round(float(pt) * TWIPS_PER_PT))


def to_emu(pt: float) -> int:
    """pt → EMU（1pt = 12700 EMU）。"""
    return int(round(float(pt) * EMU_PER_PT))


def convert(value: float, unit: str) -> int:
    """统一换算入口，unit 取 'twip' 或 'emu'。"""
    unit = unit.lower()
    if unit == "twip":
        return to_twip(value)
    if unit == "emu":
        return to_emu(value)
    raise ValueError(f"未知单位：{unit}（只支持 twip / emu）")


# --------------------------------------------------------------------------
# 分节 / 页面
# --------------------------------------------------------------------------
def setup_page_section(section, width_pt: float, height_pt: float) -> None:
    """页尺寸 = PDF 页尺寸，四边页边距与页眉页脚距离全部为 0。

    页边距必须为 0：framePr 用 page 锚点时坐标从纸张左上角量起，
    留边距会让所有内容整体偏移。
    """
    section.page_width = Twips(to_twip(width_pt))
    section.page_height = Twips(to_twip(height_pt))
    section.left_margin = Twips(0)
    section.right_margin = Twips(0)
    section.top_margin = Twips(0)
    section.bottom_margin = Twips(0)
    section.header_distance = Twips(0)
    section.footer_distance = Twips(0)
    section.gutter = Twips(0)


def new_page_section(doc, width_pt: float, height_pt: float):
    """新增一节并从新页开始，返回该节。"""
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    setup_page_section(section, width_pt, height_pt)
    return section


# --------------------------------------------------------------------------
# 段落框架 framePr
# --------------------------------------------------------------------------
def _ensure_rfonts(run, latin: str, east_asia: str) -> None:
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        # rFonts 必须是 rPr 的第一个子元素（rStyle 之后）
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), latin)
    rFonts.set(qn("w:hAnsi"), latin)
    rFonts.set(qn("w:eastAsia"), east_asia)
    rFonts.set(qn("w:cs"), latin)


def _rgb(color: Sequence[int] | None) -> RGBColor | None:
    if not color:
        return None
    r, g, b = (max(0, min(255, int(c))) for c in color[:3])
    return RGBColor(r, g, b)


def _set_frame(paragraph, x_pt: float, y_pt: float, w_pt: float) -> None:
    """给段落注入 w:framePr，绝对定位到 page 左上角坐标系。"""
    pPr = paragraph._p.get_or_add_pPr()
    framePr = OxmlElement("w:framePr")
    framePr.set(qn("w:w"), str(max(1, to_twip(w_pt))))
    framePr.set(qn("w:x"), str(to_twip(x_pt)))
    framePr.set(qn("w:y"), str(to_twip(y_pt)))
    framePr.set(qn("w:hAnchor"), "page")
    framePr.set(qn("w:vAnchor"), "page")
    framePr.set(qn("w:wrap"), "none")
    framePr.set(qn("w:hSpace"), "0")
    framePr.set(qn("w:vSpace"), "0")
    pPr.insert_element_before(framePr, *_PPR_AFTER_FRAME)


def _disable_auto_space(paragraph) -> None:
    """关掉 Word 的「自动调整中西文/中文与数字之间的间距」。

    Word 默认在 CJK 与拉丁/数字交界处塞进约 1/8 em 的空白（autoSpaceDE/DN）。
    一行里中英混排往往有好几处交界，累计能把整行撑宽十几磅，于是本来刚好
    一行放得下的文字就折行了 —— 这是「转完发现换行位置变了」的主因。
    """
    pPr = paragraph._p.get_or_add_pPr()
    for tag in ("w:autoSpaceDE", "w:autoSpaceDN"):
        el = OxmlElement(tag)
        el.set(qn("w:val"), "0")
        pPr.insert_element_before(
            el,
            "w:bidi",
            "w:adjustRightInd",
            "w:snapToGrid",
            "w:spacing",
            "w:ind",
            "w:contextualSpacing",
            "w:mirrorIndents",
            "w:suppressOverlap",
            "w:jc",
            "w:textDirection",
            "w:textAlignment",
            "w:outlineLvl",
            "w:rPr",
            "w:sectPr",
        )


def add_frame_text(
    container,
    text: str,
    rect: Sequence[float],
    *,
    font_latin: str = "Arial",
    font_east_asia: str = "宋体",
    size_pt: float = 10.0,
    bold: bool = False,
    italic: bool = False,
    color: Sequence[int] | None = None,
    align: str = "left",
    width_pad_pt: float = 0.2,
    line_spacing: float = 1.0,
    superscript: bool = False,
    underline: bool = False,
):
    """在 rect=(x0,y0,x1,y1) 处放一段绝对定位的文字，返回该段落。

    - 框宽固定给足（span 宽 + 余量），否则 Word 会自动折行把一条文字裂成两行。
    - 行距用 lineRule=auto（不用 exact，exact 会裁掉上伸部）。
    """
    x0, y0, x1, y1 = rect
    paragraph = container.add_paragraph()

    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = line_spacing
    pf.left_indent = Pt(0)
    pf.right_indent = Pt(0)
    pf.first_line_indent = Pt(0)
    pf.widow_control = False

    _disable_auto_space(paragraph)

    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    if align in ("center", "right"):
        paragraph.alignment = (
            WD_ALIGN_PARAGRAPH.CENTER if align == "center" else WD_ALIGN_PARAGRAPH.RIGHT
        )

    _set_frame(paragraph, x0, y0, max(1.0, (x1 - x0)) + width_pad_pt)

    run = paragraph.add_run(text)
    run.font.size = Pt(max(1.0, size_pt))
    run.bold = bool(bold)
    run.italic = bool(italic)
    if superscript:
        run.font.superscript = True
    if underline:
        run.font.underline = True
    rgb = _rgb(color)
    if rgb is not None:
        run.font.color.rgb = rgb
    _ensure_rfonts(run, font_latin or "Arial", font_east_asia or font_latin or "宋体")
    return paragraph


def graphics_paragraph(container):
    """每页一个「图形承载段落」：所有锚定图片都塞进同一段落。

    图片锚定到 page 后仍需要一个 run 宿主段落；若每个图单独建段落，
    这些空段落会在正文流里堆积、把内容顶到下一页。故统一塞进一个
    段落，并把它也做成 1pt 宽的框架，彻底脱离正文流。
    """
    paragraph = container.add_paragraph()
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    pf.left_indent = Pt(0)
    pf.first_line_indent = Pt(0)
    _set_frame(paragraph, 0.0, 0.0, 1.0)

    # 段落本身的字体缩到最小，避免撑高
    pPr = paragraph._p.get_or_add_pPr()
    rPr = OxmlElement("w:rPr")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "2")
    rPr.append(sz)
    pPr.append(rPr)
    return paragraph


# --------------------------------------------------------------------------
# 绝对定位图片（wp:anchor）
# --------------------------------------------------------------------------
def add_anchored_picture(
    doc,
    stream: bytes,
    rect: Sequence[float],
    *,
    paragraph=None,
    behind: bool = False,
    z: int | None = None,
    name: str = "Picture",
):
    """把图片以浮动方式锚定到页面坐标系 (x0,y0)-(x1,y1)。

    - 图片走原始字节插入，不截图（保留原始分辨率）。
    - allowOverlap=1：公章常与正文重叠，必须允许。
    - behind=True 时垫到文字下方（矢量线条类），否则压在文字上（印章类）。
    """
    x0, y0, x1, y1 = rect
    width, height = x1 - x0, y1 - y0
    if width <= 0.4 or height <= 0.4:
        return None

    rId, _image = doc.part.get_or_add_image(io.BytesIO(stream))
    if paragraph is None:
        paragraph = graphics_paragraph(doc)

    shape_id = next(_SHAPE_SEQ)
    depth = 251658240 + (z if z is not None else 0)
    drawing = parse_xml(
        '<w:drawing {ns}>'
        '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0"'
        ' relativeHeight="{depth}" behindDoc="{behind}" locked="0"'
        ' layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="page"><wp:posOffset>{x}</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="page"><wp:posOffset>{y}</wp:posOffset></wp:positionV>'
        '<wp:extent cx="{cx}" cy="{cy}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        '<wp:wrapNone/>'
        '<wp:docPr id="{sid}" name="{name}"/>'
        '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:pic>'
        '<pic:nvPicPr><pic:cNvPr id="{sid}" name="{name}"/><pic:cNvPicPr/></pic:nvPicPr>'
        '<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
        '</pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing>'.format(
            ns=nsdecls("w", "wp", "a", "pic", "r"),
            depth=depth,
            behind=1 if behind else 0,
            x=to_emu(x0),
            y=to_emu(y0),
            cx=to_emu(width),
            cy=to_emu(height),
            sid=shape_id,
            name=name,
            rid=rId,
        )
    )

    run = paragraph.add_run()
    run._element.append(drawing)
    return paragraph


# --------------------------------------------------------------------------
# 浮动表格（tblpPr）
# --------------------------------------------------------------------------
def _set_tbl_borders(table, size: int = 4, color: str = "000000") -> None:
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(size))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tblPr.insert_element_before(borders, "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook")


def set_cell_borderless(cell) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "nil")
        borders.append(el)
    tcPr.append(borders)


def add_floating_table(
    doc,
    rows: Sequence[Sequence[str]],
    rect: Sequence[float],
    *,
    col_widths: Sequence[float] | None = None,
    row_heights: Sequence[float] | None = None,
    font_latin: str = "Arial",
    font_east_asia: str = "宋体",
    size_pt: float = 9.0,
    bordered: bool = True,
    border_size: int = 4,
    cell_pad: tuple[float, float] = (2.0, 1.0),
):
    """生成**真正的 Word 表格**并浮到页面坐标处（w:tblpPr）。

    为什么不用普通表格：正文流里的表格会从页顶开始排，与 framePr 绝对定位的
    文字完全错位。tblpPr + vertAnchor/horzAnchor=page 才能让表格也吃到页面坐标。
    """
    x0, y0, x1, y1 = rect
    n_rows = max(1, len(rows))
    n_cols = max(1, max(len(r) for r in rows))

    table = doc.add_table(rows=n_rows, cols=n_cols)
    table.autofit = False
    tbl = table._tbl
    tblPr = tbl.tblPr

    # 1) 位置：锚定页面
    tblpPr = OxmlElement("w:tblpPr")
    tblpPr.set(qn("w:leftFromText"), "0")
    tblpPr.set(qn("w:rightFromText"), "0")
    tblpPr.set(qn("w:topFromText"), "0")
    tblpPr.set(qn("w:bottomFromText"), "0")
    tblpPr.set(qn("w:vertAnchor"), "page")
    tblpPr.set(qn("w:horzAnchor"), "page")
    tblpPr.set(qn("w:tblpX"), str(to_twip(x0)))
    tblpPr.set(qn("w:tblpY"), str(to_twip(y0)))
    tblPr.insert_element_before(tblpPr, *_TBLPR_AFTER_POS)

    overlap = OxmlElement("w:tblOverlap")
    overlap.set(qn("w:val"), "never")
    tblPr.insert_element_before(overlap, *_TBLPR_AFTER_POS[1:])

    # 2) 总宽 + 固定布局 + 零单元格边距
    total_w = x1 - x0
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.insert_element_before(tblW, *_TBLPR_AFTER_POS[4:])
    tblW.set(qn("w:type"), "dxa")
    tblW.set(qn("w:w"), str(to_twip(total_w)))

    # table.autofit=False 已写入 tblLayout，重复写会让 Word 判定结构非法
    layout = tblPr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tblPr.insert_element_before(layout, "w:tblCellMar", "w:tblLook")
    layout.set(qn("w:type"), "fixed")

    cell_mar = OxmlElement("w:tblCellMar")
    pad_left, pad_top = cell_pad
    for edge, value in (("top", pad_top), ("left", pad_left), ("bottom", 0.0), ("right", pad_left)):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:w"), str(to_twip(value)))
        el.set(qn("w:type"), "dxa")
        cell_mar.append(el)
    tblPr.insert_element_before(cell_mar, "w:tblLook")

    if bordered:
        _set_tbl_borders(table, size=border_size)

    # 3) 列宽 / 行高
    widths = list(col_widths or [])
    if len(widths) != n_cols:
        unit = total_w / n_cols
        widths = [unit] * n_cols
    for idx, w in enumerate(widths):
        table.columns[idx].width = Twips(to_twip(w))

    heights = list(row_heights or [])
    for r_idx, row in enumerate(table.rows):
        trPr = row._tr.get_or_add_trPr()
        cant = OxmlElement("w:cantSplit")  # 行不跨页断开，避免表格被劈成两半
        trPr.append(cant)
        if r_idx < len(heights) and heights[r_idx] > 0:
            tr_h = OxmlElement("w:trHeight")
            tr_h.set(qn("w:val"), str(to_twip(heights[r_idx])))
            tr_h.set(qn("w:hRule"), "atLeast")
            trPr.append(tr_h)
        for c_idx, cell in enumerate(row.cells):
            if c_idx < len(widths):
                cell.width = Twips(to_twip(widths[c_idx]))

    # 4) 单元格文本
    for r_idx, values in enumerate(rows):
        for c_idx in range(n_cols):
            text = values[c_idx] if c_idx < len(values) else ""
            cell = table.cell(r_idx, c_idx)
            paragraph = cell.paragraphs[0]
            pf = paragraph.paragraph_format
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)
            pf.line_spacing = 1.0
            pf.left_indent = Pt(0)
            pf.first_line_indent = Pt(0)
            _disable_auto_space(paragraph)  # 否则单元格里中英混排会被撑宽、挤成两行
            run = paragraph.add_run(text)
            run.font.size = Pt(max(1.0, size_pt))
            _ensure_rfonts(run, font_latin, font_east_asia)
    return table
