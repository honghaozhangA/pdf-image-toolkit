"""扫描件 OCR：把无文字层的 PDF 抽成可检索文本（可选能力）。

引擎选型与参数来自 scanned-pdf-ocr-pipeline 技能的实测结论：
- 本机首选 ``rapidocr-onnxruntime``：纯 wheel、自带中文模型、免编译；
- **dpi=120 是甜点**：145/170 质量几乎不变，只是慢；
- OCR 后必须清洗（站点水印行、孤立页码、连续空行），否则污染后续检索；
- 长任务必须**断点续跑**：逐页落盘，重跑跳过已存在的页。

rapidocr 是可选依赖，未安装时本模块只报错不崩：转图片/转Word/盖章等功能不受影响。
"""
from __future__ import annotations

import os
import re
import time

import fitz

__all__ = ["ocr_available", "ocr_pdf", "clean_text", "estimate_minutes"]

DEFAULT_DPI = 120
SECONDS_PER_PAGE = 5.0

# 常见站点水印行（识别后必须删掉，否则每页重复污染）
_WATERMARK_PATTERNS = [
    re.compile(r"关注.{0,12}公众号"),
    re.compile(r"获取更多.{0,10}资料"),
    re.compile(r"扫码.{0,8}关注"),
    re.compile(r"微信.{0,6}搜索"),
]
_PAGE_NO_LINE = re.compile(r"^\s*[-—_–]?\s*\d{1,4}\s*[-—_–]?\s*$")
_MULTI_BLANK = re.compile(r"\n{3,}")

_engine = None


def ocr_available() -> bool:
    try:
        import rapidocr_onnxruntime  # noqa: F401

        return True
    except Exception:
        return False


def _get_engine():
    global _engine
    if _engine is None:
        from rapidocr_onnxruntime import RapidOCR

        _engine = RapidOCR()
    return _engine


def estimate_minutes(pages: int, dpi: int = DEFAULT_DPI) -> float:
    per_page = SECONDS_PER_PAGE * (dpi / DEFAULT_DPI) ** 1.2
    return round(pages * per_page / 60.0, 1)


def clean_text(text: str, drop_page_numbers: bool = True) -> str:
    """四步清洗：删水印行 → 删孤立页码 → 压缩空行。"""
    if not text:
        return ""
    kept: list[str] = []
    for line in text.splitlines():
        stripped = line.strip()
        if not stripped:
            kept.append("")
            continue
        if any(pattern.search(stripped) for pattern in _WATERMARK_PATTERNS):
            continue
        if drop_page_numbers and _PAGE_NO_LINE.match(stripped):
            continue
        kept.append(line.rstrip())
    return _MULTI_BLANK.sub("\n\n", "\n".join(kept)).strip()


def _page_text(page: fitz.Page, engine, dpi: int, tmp_png: str) -> str:
    existing = page.get_text().strip()
    if len(existing) > 30:  # 有文字层就别浪费 OCR
        return existing

    pix = page.get_pixmap(dpi=dpi, alpha=False)
    pix.save(tmp_png)
    result, _elapsed = engine(tmp_png)
    if not result:
        return ""
    # result: [[box, text, score], ...]，按 y 再按 x 排序保证阅读顺序
    def sort_key(item):
        box = item[0]
        ys = [pt[1] for pt in box]
        xs = [pt[0] for pt in box]
        return (round(sum(ys) / len(ys) / 8), min(xs))

    lines = [str(item[1]) for item in sorted(result, key=sort_key)]
    return "\n".join(lines)


def ocr_pdf(
    src: str,
    out_dir: str | None = None,
    *,
    dpi: int = DEFAULT_DPI,
    t2s: bool = False,
    progress=None,
    cancel_flag=None,
    max_pages: int | None = None,
) -> dict:
    """把 PDF 的每页识别成文本，逐页落盘可断点续跑，最后合并成一个 .txt。"""
    if not ocr_available():
        raise RuntimeError(
            "未安装 OCR 引擎 rapidocr-onnxruntime。\n"
            "在命令行执行：pip install rapidocr-onnxruntime\n"
            "（还需要 opencc-python-reimplemented 才能繁转简）"
        )
    if not os.path.isfile(src):
        raise FileNotFoundError(f"找不到 PDF：{src}")

    out_dir = out_dir or os.path.join(os.path.dirname(os.path.abspath(src)), "ocr_out")
    base = os.path.splitext(os.path.basename(src))[0]
    page_dir = os.path.join(out_dir, "_pages", base)
    os.makedirs(page_dir, exist_ok=True)

    doc = fitz.open(src)
    report = {
        "source": os.path.abspath(src),
        "pages": len(doc),
        "ocr_pages": 0,
        "reused_pages": 0,
        "skipped_pages": 0,
        "chars": 0,
        "elapsed_ms": 0,
        "output": "",
        "notes": [],
    }
    started = time.perf_counter()
    try:
        if doc.needs_pass:
            raise RuntimeError("PDF 已加密，无法识别。")
        total = len(doc)
        if max_pages:
            total = min(total, max_pages)

        engine = _get_engine()
        tmp_png = os.path.join(page_dir, "_render_tmp.png")
        texts: list[str] = []

        for page_no in range(total):
            if cancel_flag and cancel_flag():
                report["notes"].append("已取消，已识别的页已保存，可继续跑")
                break
            cache = os.path.join(page_dir, f"{page_no:04d}.txt")
            if os.path.isfile(cache):
                with open(cache, "r", encoding="utf-8") as fh:
                    texts.append(fh.read())
                report["reused_pages"] += 1
            else:
                raw = _page_text(doc[page_no], engine, dpi, tmp_png)
                if not raw.strip():
                    report["skipped_pages"] += 1
                cleaned = clean_text(raw)
                with open(cache, "w", encoding="utf-8") as fh:
                    fh.write(cleaned)
                texts.append(cleaned)
                report["ocr_pages"] += 1
            if progress:
                progress(page_no + 1, total, f"第 {page_no + 1}/{total} 页")

        if os.path.exists(tmp_png):
            try:
                os.remove(tmp_png)
            except OSError:
                pass

        merged = "\n\n".join(t for t in texts if t.strip())
        if t2s:
            try:
                from opencc import OpenCC

                merged = OpenCC("t2s").convert(merged)
            except Exception:
                report["notes"].append("未安装 opencc，繁转简已跳过")

        out_txt = os.path.join(out_dir, base + ".txt")
        with open(out_txt, "w", encoding="utf-8") as fh:
            fh.write(merged)
        report["output"] = out_txt
        report["chars"] = len(merged)
    finally:
        doc.close()
        report["elapsed_ms"] = int((time.perf_counter() - started) * 1000)

    return report
