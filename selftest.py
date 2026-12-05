"""最小自测：覆盖转图片 / 转 Word / 叠加编辑 / 原位改字 / 扫描件诊断。

打包后可用 ``pdf2img_fast.exe --selftest`` 跑同一套断言，结果写入 selftest_result.txt。
"""
from __future__ import annotations

import hashlib
import io
import json
import math
import os
import sys
import tempfile
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import fitz  # noqa: E402
from PIL import Image, ImageDraw  # noqa: E402

from pdf2img_core import convert_pdf, remove_text_watermarks  # noqa: E402


def _make_contract_pdf(path: str, pages: int = 1, with_table: bool = True) -> None:
    """造一份含中文正文 + 表格 + 矢量公章 + 位图的合同样张。"""
    doc = fitz.open()
    for index in range(pages):
        page = doc.new_page(width=595, height=842)
        page.insert_text((72, 72), f"Contract No. 2026-00{index + 1}", fontsize=14, fontname="helv")
        page.insert_text((72, 100), "甲方：某某科技有限公司", fontsize=10.5, fontname="china-s")
        page.insert_text((72, 118), "乙方：另一家公司（盖章处）", fontsize=10.5, fontname="china-s")
        page.insert_text((72, 200), "WATERMARK", fontsize=40, color=(0.85, 0.85, 0.85), fontname="helv")

        if with_table:
            xs = [72, 222, 322, 442]
            ys = [300, 324, 348]
            for x in xs:
                page.draw_line((x, ys[0]), (x, ys[-1]), color=(0, 0, 0), width=0.8)
            for y in ys:
                page.draw_line((xs[0], y), (xs[-1], y), color=(0, 0, 0), width=0.8)
            cells = [["项目", "数量", "单价"], ["螺栓", "12", "3.50"]]
            for r in range(2):
                for c in range(3):
                    page.insert_text((xs[c] + 4, ys[r] + 16), cells[r][c], fontsize=9, fontname="china-s")

        # 矢量公章：圆 + 放射线 + 红字
        page.draw_circle((450, 700), 45, color=(0.9, 0.1, 0.1), fill=(1, 1, 1))
        for i in range(12):
            angle = i * math.pi / 6
            page.draw_line(
                (450, 700),
                (450 + 40 * math.cos(angle), 700 + 40 * math.sin(angle)),
                color=(0.9, 0.1, 0.1),
                width=1.2,
            )
        page.insert_text((420, 705), "XX公司", fontsize=10, fontname="china-s", color=(0.9, 0.1, 0.1))

        buf = io.BytesIO()
        Image.new("RGB", (80, 60), (30, 120, 200)).save(buf, "PNG")
        page.insert_image(fitz.Rect(72, 600, 152, 660), stream=buf.getvalue())

    doc.save(path)
    doc.close()


def _make_seal_png(path: str, size: int = 360) -> None:
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    draw.ellipse((8, 8, size - 8, size - 8), outline=(220, 20, 20, 255), width=8)
    draw.line((size // 2, 30, size // 2, size - 30), fill=(220, 20, 20, 255), width=4)
    img.save(path)


def _make_signature_jpg(path: str) -> None:
    img = Image.new("RGB", (500, 200), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw.line((40, 150, 140, 60, 240, 160, 340, 70, 460, 140), fill=(10, 10, 10), width=6)
    img.save(path)


# --------------------------------------------------------------------------
# 1. 转图片（原有功能回归）
# --------------------------------------------------------------------------
def test_image_export(tmp: str) -> None:
    pdf_path = os.path.join(tmp, "sample.pdf")
    out_dir = os.path.join(tmp, "out")

    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((72, 72), "Contract body", fontsize=14)
    page.insert_text((72, 200), "WATERMARK", fontsize=48, color=(0.85, 0.85, 0.85))
    page.draw_circle((450, 600), 40, color=(1, 0, 0), fill=(1, 0, 0))
    page.insert_text((425, 605), "SEAL", fontsize=12, color=(1, 1, 1))
    drawings_before = len(page.get_drawings())
    doc.save(pdf_path)
    doc.close()

    outputs = convert_pdf(pdf_path, out_dir, dpi=72, fmt="png", watermark_patterns=["WATERMARK"])
    assert len(outputs) == 1, outputs
    assert outputs[0].endswith(".png")
    assert os.path.getsize(outputs[0]) > 0

    jpg_outputs = convert_pdf(pdf_path, out_dir, dpi=72, fmt="jpg", jpeg_quality=90)
    assert jpg_outputs[0].endswith(".jpg")
    assert os.path.getsize(jpg_outputs[0]) > 0

    doc = fitz.open(pdf_path)
    page = doc[0]
    removed = remove_text_watermarks(page, ["WATERMARK"])
    assert removed > 0, removed
    assert "WATERMARK" not in page.get_text()
    assert len(page.get_drawings()) >= drawings_before
    doc.close()

    # 取消标志：传入恒为 True 的回调应立即返回空列表
    cancelled = convert_pdf(pdf_path, out_dir, dpi=72, cancel_flag=lambda: True)
    assert cancelled == [], cancelled


# --------------------------------------------------------------------------
# 2. 坐标层与字体映射
# --------------------------------------------------------------------------
def test_layout_units() -> None:
    import docx_layout as dl

    assert dl.to_twip(72) == 1440, dl.to_twip(72)
    assert dl.to_emu(72) == 914400, dl.to_emu(72)
    assert dl.convert(1, "twip") == 20
    assert dl.convert(1, "emu") == 12700
    try:
        dl.convert(1, "px")
    except ValueError:
        pass
    else:
        raise AssertionError("未知单位应抛 ValueError")

    from font_map import clean_font_name, looks_bold, map_font

    assert clean_font_name("ABCDEE+SimSun") == "SimSun"
    assert clean_font_name("") == ""
    assert map_font("ABCDEE+SimSun") == ("SimSun", "宋体")
    assert map_font("MicrosoftYaHei")[1] == "微软雅黑"
    assert map_font("KaiTi_GB2312")[1] == "楷体"
    assert map_font("TimesNewRoman,Bold")[0] == "Times New Roman"
    assert looks_bold("Arial-BoldMT") is True
    assert looks_bold("Arial") is False


# --------------------------------------------------------------------------
# 3. PDF → DOCX
# --------------------------------------------------------------------------
def test_pdf_to_docx(tmp: str) -> None:
    from pdf_convert_core import ScannedPDFError, convert_pdf_to_docx

    pdf_path = os.path.join(tmp, "conv.pdf")
    docx_path = os.path.join(tmp, "conv.docx")
    _make_contract_pdf(pdf_path, pages=2)

    report = convert_pdf_to_docx(pdf_path, docx_path)
    assert report["page_count"] == 2, report
    assert report["frame_count"] >= 6, report["frame_count"]  # 每页至少 3 行正文 + 公章文字
    assert report["tables"] == 2, report["tables"]  # 两页各一张表
    assert report["images"] == 2, report["images"]
    assert not report["failed_pages"], report["failed_pages"]
    assert os.path.isfile(docx_path) and os.path.getsize(docx_path) > 1000

    # docx 内部 XML 必须可解析，且结构齐备
    with zipfile.ZipFile(docx_path) as z:
        names = z.namelist()
        assert "word/document.xml" in names
        xml = z.read("word/document.xml").decode("utf-8")
        assert z.testzip() is None
    assert xml.count("<w:framePr") >= 6, xml.count("<w:framePr")
    assert "<w:tblpPr" in xml
    assert "<wp:anchor" in xml

    from lxml import etree

    etree.fromstring(xml.encode("utf-8"))  # XML 结构非法会在这里炸

    import docx

    check = docx.Document(docx_path)
    assert len(check.sections) == 2, len(check.sections)
    # 页尺寸与 PDF 一致（误差 ≤ 1 twip）
    assert abs(check.sections[0].page_width.twips - 11900) <= 1, check.sections[0].page_width.twips
    assert check.sections[0].left_margin.twips == 0

    # 报告 JSON 落盘
    assert os.path.isfile(os.path.join(tmp, "conv.report.json"))
    with open(os.path.join(tmp, "conv.report.json"), encoding="utf-8") as fh:
        assert json.load(fh)["page_count"] == 2

    # 扫描件必须被拦下，不能静默产出空文档
    scan_pdf = os.path.join(tmp, "scan.pdf")
    img = Image.new("RGB", (600, 800), (250, 250, 250))
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    buf = io.BytesIO()
    img.save(buf, "PNG")
    page.insert_image(fitz.Rect(0, 0, 595, 842), stream=buf.getvalue())
    doc.save(scan_pdf)
    doc.close()

    try:
        convert_pdf_to_docx(scan_pdf, os.path.join(tmp, "scan.docx"))
    except ScannedPDFError:
        pass
    else:
        raise AssertionError("扫描件应抛 ScannedPDFError")

    allowed = convert_pdf_to_docx(
        scan_pdf, os.path.join(tmp, "scan.docx"), options=__import__("pdf_convert_core").ConvertOptions(allow_scanned=True)
    )
    assert allowed["scanned_pages"] == [1], allowed["scanned_pages"]


def test_no_wrap_widths(tmp: str) -> None:
    """回归：中英混排的长行转成 Word 后不能自己折行。

    两个成因一起验：① 框宽取了 PDF span 宽（含 kerning，比 Word 排版窄）；
    ② Word 默认在 CJK 与拉丁交界处自动加间距（autoSpaceDE/DN），把行撑宽。
    """
    import re
    import zipfile

    from font_map import map_font, measure_text
    from pdf_convert_core import convert_pdf_to_docx

    pdf_path = os.path.join(tmp, "wrap.pdf")
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    line = "甲方：XX科技有限公司    乙方：YY供应链管理有限公司（测试中英混排 autoSpace）"
    page.insert_text((72, 120), line, fontsize=10.5, fontname="china-s")
    doc.save(pdf_path)
    doc.close()

    docx_path = os.path.join(tmp, "wrap.docx")
    convert_pdf_to_docx(pdf_path, docx_path)

    with zipfile.ZipFile(docx_path) as z:
        xml = z.read("word/document.xml").decode("utf-8")

    assert xml.count('w:autoSpaceDE w:val="0"') >= 1, "未关闭 Word 的中英文自动间距"
    assert xml.count('w:autoSpaceDN w:val="0"') >= 1, "未关闭 Word 的中文与数字自动间距"

    widths = [int(v) for v in re.findall(r'<w:framePr w:w="(\d+)"', xml)]
    assert widths, "没有生成文本框"
    frame_pt = max(widths) / 20.0

    latin, east = map_font("china-s")
    measured = measure_text(line, latin, east, 10.5)
    if measured:
        assert frame_pt >= measured, f"框宽 {frame_pt:.1f}pt 小于字体自然宽度 {measured:.1f}pt"

    # 目标字体远宽于原行时：不允许把框放到压住右邻内容，改为略缩字号
    import pdf_convert_core as conv

    orig_measure = conv.measure_text
    conv.measure_text = lambda *_a, **_k: 4000.0  # 近似「换成更宽的字体」
    try:
        wide_docx = os.path.join(tmp, "wrap_wide.docx")
        rep = convert_pdf_to_docx(pdf_path, wide_docx)
    finally:
        conv.measure_text = orig_measure

    assert any("缩到" in n for n in rep["notes"]), rep["notes"]
    with zipfile.ZipFile(wide_docx) as z:
        xml2 = z.read("word/document.xml").decode("utf-8")
    wide_pt = max(int(v) for v in re.findall(r'<w:framePr w:w="(\d+)"', xml2)) / 20.0
    span_pt = 595.0 - 72.0  # 这一行从 x=72 起，最宽也只能到页面右边缘
    assert wide_pt <= span_pt + 1, f"框宽 {wide_pt:.1f}pt 超出页面可用宽度"


# --------------------------------------------------------------------------
# 4. 叠加编辑（印章 / 签名 / 骑缝章）
# --------------------------------------------------------------------------
def test_overlay_edit(tmp: str) -> None:
    from pdf_edit_core import (
        Overlay,
        apply_overlays,
        apply_perforation_seal,
        mm_to_pt,
        pt_to_mm,
        render_page_image,
    )

    assert abs(mm_to_pt(25.4) - 72.0) < 1e-6
    assert abs(pt_to_mm(72.0) - 25.4) < 1e-6

    pdf_path = os.path.join(tmp, "edit.pdf")
    seal_png = os.path.join(tmp, "seal.png")
    sig_jpg = os.path.join(tmp, "sign.jpg")
    _make_contract_pdf(pdf_path, pages=3, with_table=False)
    _make_seal_png(seal_png)
    _make_signature_jpg(sig_jpg)

    before = fitz.open(pdf_path)
    base = [
        (
            hashlib.sha256(page.get_text().encode("utf-8")).hexdigest(),
            len(page.get_drawings()),
            len(page.get_images(full=True)),
        )
        for page in before
    ]
    before.close()

    out_path = os.path.join(tmp, "edit_out.pdf")
    overlays = [
        Overlay(path=seal_png, page=0, anchor="bottom-right", margin_x=24, margin_y=24, width=120, height=120, opacity=0.85),
        Overlay(path=sig_jpg, page=1, anchor="point", x=150, y=600, width=180, height=60, remove_white=True, rotation=8),
    ]
    report = apply_overlays(pdf_path, overlays, out_path)
    assert report.verified, report.checks
    assert report.inserted == 2, report.inserted
    assert all(report.checks.values()), report.checks
    assert os.path.isfile(pdf_path + ".bak")

    after = fitz.open(out_path)
    for idx, (text_sha, drawings, images) in enumerate(base):
        page = after[idx]
        assert hashlib.sha256(page.get_text().encode("utf-8")).hexdigest() == text_sha, f"第{idx + 1}页文字被改动"
        assert len(page.get_drawings()) >= drawings, f"第{idx + 1}页矢量被破坏"
        expected_min = images + (1 if idx in (0, 1) else 0)
        got = len(page.get_images(full=True))
        # 下界判定：多页共用 /Resources 时，插图会让别的页资源表也出现该对象（不渲染）
        assert got >= expected_min, (idx, got, expected_min)
    after.close()

    # 不允许覆盖原文件
    try:
        apply_overlays(pdf_path, overlays, pdf_path)
    except ValueError:
        pass
    else:
        raise AssertionError("目标与原文件相同时应拒绝")

    # 骑缝章：3 页各贴 1 片
    perf_path = os.path.join(tmp, "perf.pdf")
    perf = apply_perforation_seal(pdf_path, perf_path, seal_png, pages=[0, 1, 2], height_pt=90)
    assert perf.verified, perf.checks
    assert perf.inserted == 3, perf.inserted

    # 预览渲染
    thumb = render_page_image(pdf_path, 0, max_px=400)
    assert max(thumb.size) <= 420, thumb.size


def test_overlay_shared_resources(tmp: str) -> None:
    """回归：多页共用资源字典的 PDF，图片计数会「膨胀」，不能因此判定校验失败。

    这类 PDF 上插图后，未插图的页也会在 /Resources 里看到该图片对象（内容流不引用它，
    画面不变）。早期用「图片数 == 原数 + 插入数」的等号判定，会直接拒绝保存。
    """
    from pdf_edit_core import Overlay, apply_overlays

    seal_png = os.path.join(tmp, "seal_shared.png")
    _make_seal_png(seal_png)

    pdf_path = os.path.join(tmp, "shared.pdf")
    doc = fitz.open()
    for i in range(3):
        page = doc.new_page(width=595, height=842)
        page.insert_text((72, 72), f"Page {i + 1}", fontsize=12, fontname="helv")
    doc.save(pdf_path, garbage=1, deflate=True)
    doc.close()

    out_path = os.path.join(tmp, "shared_out.pdf")
    report = apply_overlays(
        pdf_path,
        [Overlay(path=seal_png, page=0, anchor="bottom-right", margin_x=20, margin_y=20, width=100, height=100)],
        out_path,
    )
    assert report.verified, report.checks
    assert all(report.checks.values()), report.checks
    assert report.inserted == 1, report.inserted
    assert os.path.isfile(out_path)


# --------------------------------------------------------------------------
# 5. 原位改字
# --------------------------------------------------------------------------
def test_text_edit(tmp: str) -> None:
    from pdf_text_edit import apply_text_map, build_mapping_by_replace, extract_fields

    pdf_path = os.path.join(tmp, "text.pdf")
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((72, 72), "PRODUCT SPECIFICATION", fontsize=16, fontname="hebo")
    page.insert_text((72, 100), "Material: LVT-02", fontsize=10, fontname="helv")
    page.insert_text((72, 120), "Room 1201", fontsize=10, fontname="helv")
    page.draw_circle((450, 700), 45, color=(0.9, 0.1, 0.1))
    doc.save(pdf_path)
    doc.close()

    fields = extract_fields(pdf_path)
    texts = [f.text.strip() for f in fields]
    assert "PRODUCT SPECIFICATION" in texts, texts
    assert "Material: LVT-02" in texts, texts
    assert len(fields) >= 3, len(fields)

    mapping, unmatched = build_mapping_by_replace(fields, [("Material: LVT-02", "材质：LVT-02")])
    assert "Material: LVT-02" not in unmatched
    assert len(mapping) == 1

    title = next(f for f in fields if f.text.strip() == "PRODUCT SPECIFICATION")
    mapping[title.key] = "产品技术规格书"

    drawings_before = len(fitz.open(pdf_path)[0].get_drawings())
    out_path = os.path.join(tmp, "text_out.pdf")
    report = apply_text_map(pdf_path, out_path, mapping)
    assert report["replaced"] == 2, report
    assert report["graphics_preserved"] is True, report

    out = fitz.open(out_path)
    text = out[0].get_text()
    assert "产品技术规格书" in text, text
    assert "材质：LVT-02" in text, text
    assert len(out[0].get_drawings()) >= drawings_before, "公章被破坏"
    out.close()


# --------------------------------------------------------------------------
# 6. 扫描件诊断
# --------------------------------------------------------------------------
def test_probe(tmp: str) -> None:
    from pdf_ocr import clean_text, ocr_available
    from pdf_probe import probe_pdf

    text_pdf = os.path.join(tmp, "probe_text.pdf")
    _make_contract_pdf(text_pdf, pages=1, with_table=False)
    probe = probe_pdf(text_pdf)
    assert probe.kind == "text", probe.describe()

    scan_pdf = os.path.join(tmp, "probe_scan.pdf")
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    buf = io.BytesIO()
    Image.new("RGB", (595, 842), (255, 255, 255)).save(buf, "PNG")
    page.insert_image(fitz.Rect(0, 0, 595, 842), stream=buf.getvalue())
    doc.save(scan_pdf)
    doc.close()
    assert probe_pdf(scan_pdf).kind == "scanned"

    cleaned = clean_text("正文第一行\n关注XX公众号获取更多资料\n第 12 页\n\n\n末行")
    assert "公众号" not in cleaned
    assert "正文第一行" in cleaned
    assert isinstance(ocr_available(), bool)


def main() -> None:
    tmp = tempfile.mkdtemp(prefix="pdf2img_selftest_")
    test_layout_units()
    test_image_export(tmp)
    test_probe(tmp)
    test_text_edit(tmp)
    test_overlay_edit(tmp)
    test_overlay_shared_resources(tmp)
    test_pdf_to_docx(tmp)
    test_no_wrap_widths(tmp)

    print("SELFTEST OK")
    print("workspace:", tmp)


if __name__ == "__main__":
    main()
