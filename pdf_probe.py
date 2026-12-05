"""PDF 体检：判断是「文字层 PDF」还是「扫描件」。

判据来自 scanned-pdf-ocr-pipeline 技能的实测经验：
抽样首尾若干页，统计字符数与有字页比例；字符总数 < 50 或有字页比例 < 10%
即判定为扫描件。不要看到抽出内容少就直接上 OCR，也不要对文字层 PDF 白跑 OCR。
"""
from __future__ import annotations

import os
from dataclasses import dataclass, field

import fitz

__all__ = ["ProbeResult", "probe_pdf", "page_is_scanned"]

SCAN_CHAR_THRESHOLD = 50
SCAN_PAGE_RATIO = 0.10
TEXT_PAGE_MIN_CHARS = 30


@dataclass
class ProbeResult:
    path: str
    pages: int = 0
    sampled: int = 0
    chars: int = 0
    text_pages: int = 0
    image_pages: int = 0
    kind: str = "text"  # text | scanned | mixed | empty
    note: str = ""
    sample_pages: list[int] = field(default_factory=list)

    @property
    def scanned(self) -> bool:
        return self.kind == "scanned"

    @property
    def text_ratio(self) -> float:
        return self.text_pages / self.sampled if self.sampled else 0.0

    def describe(self) -> str:
        if self.kind == "scanned":
            return f"扫描件（{self.pages} 页，抽 {self.sampled} 页仅 {self.chars} 字符），需先 OCR"
        if self.kind == "mixed":
            return f"混合型（有字页占 {self.text_ratio:.0%}），可能部分页是扫描图"
        if self.kind == "empty":
            return "空白文档（没有文字也没有图片）"
        return f"文字型（{self.pages} 页，抽样 {self.chars} 字符）"


def page_is_scanned(page: fitz.Page) -> bool:
    """单页判定：几乎没有文字但整页被图片覆盖。"""
    text = page.get_text().strip()
    if len(text) > TEXT_PAGE_MIN_CHARS:
        return False
    page_area = abs(page.rect.get_area()) or 1.0
    covered = 0.0
    for info in page.get_image_info():
        rect = fitz.Rect(info["bbox"])
        covered += abs(rect.get_area())
    return covered / page_area > 0.5


def probe_pdf(path: str, password: str | None = None, sample_limit: int = 24) -> ProbeResult:
    """抽样体检，返回判定结果。不会修改文件。"""
    if not os.path.isfile(path):
        raise FileNotFoundError(f"找不到 PDF：{path}")

    doc = fitz.open(path)
    try:
        if doc.needs_pass:
            if not password or not doc.authenticate(password):
                raise RuntimeError("PDF 已加密，需要密码。")
        total = len(doc)
        result = ProbeResult(path=path, pages=total)

        if total <= sample_limit:
            indexes = list(range(total))
        else:
            head = sample_limit // 2
            indexes = list(range(head)) + list(range(total - (sample_limit - head), total))
        result.sample_pages = indexes

        for idx in indexes:
            page = doc[idx]
            text = page.get_text().strip()
            result.chars += len(text)
            result.sampled += 1
            if len(text) > TEXT_PAGE_MIN_CHARS:
                result.text_pages += 1
            if page.get_image_info():
                result.image_pages += 1

        if result.sampled == 0:
            result.kind = "empty"
            result.note = "文档没有页面"
        elif result.chars < SCAN_CHAR_THRESHOLD and result.image_pages:
            result.kind = "scanned"
        elif result.text_ratio < SCAN_PAGE_RATIO and result.image_pages:
            result.kind = "scanned"
        elif result.image_pages == 0 and result.chars == 0:
            result.kind = "empty"
        elif result.text_ratio < 0.5:
            result.kind = "mixed"
        else:
            result.kind = "text"
        return result
    finally:
        doc.close()
