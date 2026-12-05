"""PDF 转图片核心逻辑：每页一张、保留公章、可选按文字关键词去水印。"""
from __future__ import annotations

import os
import re
import sys

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
for _extra in ("vendor", "vendor_runtime"):
    _path = os.path.join(BASE_DIR, _extra)
    if os.path.isdir(_path) and _path not in sys.path:
        sys.path.insert(0, _path)

import fitz  # PyMuPDF


def parse_patterns(text: str) -> list[str]:
    """把界面里的「关键词 | 正则」字符串拆成列表。"""
    if not text:
        return []
    return [p.strip() for p in re.split(r"[|｜]", text) if p.strip()]


def remove_text_watermarks(page: fitz.Page, patterns: list[str]) -> int:
    """
    只删除命中的文字水印，不碰图片和矢量图形，因此公章会被保留。
    返回实际命中的红标矩形数量。
    """
    if not patterns:
        return 0

    rects: list[fitz.Rect] = []

    # 1) 按行匹配正则：水印常被拆成多个 word，按行拼回去更稳
    words = page.get_text("words", sort=True)
    lines: dict[tuple[int, int], list[tuple]] = {}
    for w in words:
        lines.setdefault((w[5], w[6]), []).append(w)

    for items in lines.values():
        line_text = " ".join(w[4] for w in items)
        if any(re.search(p, line_text, re.I) for p in patterns):
            rects.extend(fitz.Rect(w[:4]) for w in items)

    # 2) 再用 search_for 兜底，处理单行内连续字符串的情况
    for p in patterns:
        try:
            rects.extend(page.search_for(p))
        except Exception:
            pass

    # 去重，避免重复红action
    unique: list[fitz.Rect] = []
    seen: set[tuple] = set()
    for r in rects:
        key = tuple(round(v, 2) for v in (r.x0, r.y0, r.x1, r.y1))
        if key not in seen:
            seen.add(key)
            unique.append(r)

    if not unique:
        return 0

    for r in unique:
        page.add_redact_annot(r, fill=(1, 1, 1))

    # 关键：images / graphics 都设为 NONE，只移除命中的 text
    page.apply_redactions(
        images=fitz.PDF_REDACT_IMAGE_NONE,
        graphics=fitz.PDF_REDACT_LINE_ART_NONE,
        text=fitz.PDF_REDACT_TEXT_REMOVE,
    )
    return len(unique)


def convert_pdf(
    pdf_path: str,
    out_dir: str,
    dpi: int = 300,
    fmt: str = "png",
    jpeg_quality: int = 95,
    watermark_patterns: list[str] | None = None,
    progress=None,
    cancel_flag=None,
) -> list[str]:
    """
    把单个 PDF 的每一页导出为一张图片。

    progress 回调签名：progress(page_no, page_count, filename, removed_count)
    cancel_flag 回调：返回 True 时在当前页结束后停止（已输出的图片保留）
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError(f"找不到 PDF：{pdf_path}")

    doc = fitz.open(pdf_path)
    if doc.needs_pass:
        doc.close()
        raise RuntimeError("PDF 已加密，请先用密码解除后再转换。")

    os.makedirs(out_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(pdf_path))[0]
    ext = "jpg" if fmt.lower() in ("jpg", "jpeg") else "png"
    patterns = watermark_patterns or []

    outputs: list[str] = []
    page_count = len(doc)

    for i, page in enumerate(doc, start=1):
        if cancel_flag and cancel_flag():
            break
        removed = remove_text_watermarks(page, patterns)

        # annots=True 默认开启，PDF 里的电子签章/批注会一起渲染出来
        pix = page.get_pixmap(dpi=int(dpi), annots=True, alpha=False)

        out_path = os.path.join(out_dir, f"{base}_p{i:03d}.{ext}")
        # Pixmap.save 根据扩展名选格式，jpg_quality 只对 JPG 生效
        pix.save(out_path, jpg_quality=int(jpeg_quality))

        outputs.append(out_path)
        if progress:
            progress(i, page_count, os.path.basename(out_path), removed)

    doc.close()
    return outputs
