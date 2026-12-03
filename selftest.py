"""最小自测：生成样例 PDF，验证逐页导出、去文字水印、保留矢量图形。"""
from __future__ import annotations

import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pdf2img_core import convert_pdf, remove_text_watermarks  # noqa: E402
import fitz  # noqa: E402


def main() -> None:
    tmp = tempfile.mkdtemp(prefix="pdf2img_selftest_")
    pdf_path = os.path.join(tmp, "sample.pdf")
    out_dir = os.path.join(tmp, "out")

    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((72, 72), "Contract body", fontsize=14)
    page.insert_text((72, 200), "WATERMARK", fontsize=48, color=(0.85, 0.85, 0.85))
    # 模拟矢量公章：红圈 + 文字（redaction 不能碰到它）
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

    print("SELFTEST OK")
    print("output:", outputs[0])


if __name__ == "__main__":
    main()
