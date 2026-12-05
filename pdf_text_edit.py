"""PDF 原位改字 / 双语化：按字段擦除 + 原坐标重写。

规则直接沿用 bilingual-drawing-translate 技能的实测结论：
1. **两阶段**：先把所有待替换字段擦完，再统一写；单行边擦边画会被后擦的框盖掉刚写的字。
2. **单行铁律**：中文永不换行。放不下就缩字号，绝不叠行。
3. **背景色**：仅当区域内彩色像素占比 > 55% 才取彩色底，否则纯白
   （抗锯齿灰边容易被误当成底色，把整块刷灰）。
4. **图形零损伤**：`apply_redactions` 必须传 images/graphics = NONE，
   只删文字层，公章与线条原样保留。
5. **擦除框外扩 14% 字高**：否则英文墨迹会残留成碎片。
"""
from __future__ import annotations

import json
import os
import re
from dataclasses import dataclass, field

import fitz
from PIL import Image

from safe_io import replace_with_retry

__all__ = [
    "Field",
    "extract_fields",
    "apply_text_map",
    "build_mapping_by_replace",
    "fields_to_dict",
    "describe_font",
]

GAP_RATIO = 2.5          # 列间距 / 字高，超过则切成两个字段
SPACE_RATIO = 0.30       # 词内间距 / 字高，超过则补空格
ERASE_PAD_RATIO = 0.14   # 擦除框外扩比例
WIDTH_SLACK = 1.15       # 译文允许比原字段宽 15%
MIN_FONT_SIZE = 4.0
BASELINE_RATIO = 0.30    # 基线 = bbox 底边 - 0.3 字号

_FONT_CANDIDATES = {
    "宋体": ["C:/Windows/Fonts/simsun.ttc", "C:/Windows/Fonts/simsun.ttf"],
    "黑体": ["C:/Windows/Fonts/simhei.ttf"],
    "楷体": ["C:/Windows/Fonts/simkai.ttf"],
    "仿宋": ["C:/Windows/Fonts/simfang.ttf"],
    "微软雅黑": ["C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/msyh.ttf"],
}
_FONT_FALLBACK = ["C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/simhei.ttf", "C:/Windows/Fonts/simsun.ttc"]


@dataclass
class Field:
    key: str
    page: int          # 0-based
    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    size: float
    color: tuple[int, int, int]
    font: str
    translated: str = ""

    @property
    def width(self) -> float:
        return max(0.0, self.x1 - self.x0)

    @property
    def height(self) -> float:
        return max(0.0, self.y1 - self.y0)

    @property
    def rect(self) -> fitz.Rect:
        return fitz.Rect(self.x0, self.y0, self.x1, self.y1)


def describe_font(name: str) -> str:
    """把 PDF 字体名转成便于选字体的中文族名。"""
    from font_map import map_font

    _latin, east = map_font(name)
    return east


def _resolve_font(font_name: str) -> tuple[str | None, str]:
    """按原字体族挑一个系统中文字体文件。返回 (fontfile, 族名)。"""
    family = describe_font(font_name)
    for path in _FONT_CANDIDATES.get(family, []) + _FONT_FALLBACK:
        if os.path.isfile(path):
            return path, family
    return None, family


# --------------------------------------------------------------------------
# 字段提取
# --------------------------------------------------------------------------
def _median(values: list[float]) -> float:
    if not values:
        return 0.0
    ordered = sorted(values)
    mid = len(ordered) // 2
    return ordered[mid] if len(ordered) % 2 else (ordered[mid - 1] + ordered[mid]) / 2


def _extract_page_fields(page: fitz.Page, page_no: int) -> tuple[list[Field], int]:
    fields: list[Field] = []
    rotated_lines = 0
    raw = page.get_text("rawdict")
    seq = 0

    for block in raw.get("blocks", []):
        if block.get("type", 0) != 0:
            continue
        for line in block.get("lines", []):
            direction = line.get("dir", (1, 0))
            if abs(direction[0] - 1.0) > 0.02 or abs(direction[1]) > 0.02:
                rotated_lines += 1
                continue

            chars: list[tuple[str, fitz.Rect, float, str, int]] = []
            for span in line.get("spans", []):
                for ch in span.get("chars", []):
                    text = ch.get("c", "")
                    if not text:
                        continue
                    chars.append(
                        (
                            text,
                            fitz.Rect(ch["bbox"]),
                            float(span.get("size", 10.0)),
                            span.get("font", ""),
                            int(span.get("color", 0)),
                        )
                    )
            if not chars:
                continue

            heights = [max(1.0, c[1].height) for c in chars if c[0].strip()]
            line_h = _median(heights) or _median([max(1.0, c[1].height) for c in chars]) or 10.0
            gap_threshold = GAP_RATIO * line_h

            current: list[tuple[str, fitz.Rect, float, str, int]] = []
            prev_x1: float | None = None

            def flush() -> None:
                nonlocal current, seq
                if not current:
                    return
                text = "".join(c[0] for c in current)
                if text.strip():
                    x0 = min(c[1].x0 for c in current)
                    y0 = min(c[1].y0 for c in current)
                    x1 = max(c[1].x1 for c in current)
                    y1 = max(c[1].y1 for c in current)
                    size = _median([c[2] for c in current if c[0].strip()]) or current[0][2]
                    color_int = current[0][4]
                    fields.append(
                        Field(
                            key=f"p{page_no + 1}-{seq}",
                            page=page_no,
                            text=text,
                            x0=x0,
                            y0=y0,
                            x1=x1,
                            y1=y1,
                            size=max(1.0, size),
                            color=((color_int >> 16) & 255, (color_int >> 8) & 255, color_int & 255),
                            font=current[0][3],
                        )
                    )
                    seq += 1
                current = []

            for item in chars:
                ch_text, bbox, _size, _font, _color = item
                if prev_x1 is not None and bbox.x0 - prev_x1 > gap_threshold:
                    flush()
                elif (
                    current
                    and ch_text.strip()
                    and bbox.x0 - prev_x1 > SPACE_RATIO * line_h
                    and not current[-1][0].endswith(" ")
                ):
                    current.append((" ", fitz.Rect(prev_x1, bbox.y0, bbox.x0, bbox.y1), item[2], item[3], item[4]))
                current.append(item)
                prev_x1 = bbox.x1
            flush()

    return fields, rotated_lines


def extract_fields(src: str, pages: list[int] | None = None, password: str | None = None) -> list[Field]:
    """按字段（列）提取文字，返回带坐标的 Field 列表。"""
    if not os.path.isfile(src):
        raise FileNotFoundError(f"找不到 PDF：{src}")
    doc = fitz.open(src)
    try:
        if doc.needs_pass and not (password and doc.authenticate(password)):
            raise RuntimeError("PDF 已加密，请提供正确密码。")
        targets = pages if pages is not None else list(range(len(doc)))
        out: list[Field] = []
        for page_no in targets:
            if 0 <= page_no < len(doc):
                fields, _rot = _extract_page_fields(doc[page_no], page_no)
                out.extend(fields)
        return out
    finally:
        doc.close()


def fields_to_dict(fields: list[Field]) -> dict:
    return {
        f.key: {
            "page": f.page + 1,
            "text": f.text,
            "box": [round(f.x0, 1), round(f.y0, 1), round(f.x1, 1), round(f.y1, 1)],
            "size": round(f.size, 1),
            "font": f.font,
        }
        for f in fields
    }


# --------------------------------------------------------------------------
# 背景色取样
# --------------------------------------------------------------------------
def _sample_bg(page: fitz.Page, rect: fitz.Rect) -> tuple[float, float, float]:
    clip = fitz.Rect(rect) & page.rect
    if clip.is_empty:
        return (1.0, 1.0, 1.0)
    try:
        pix = page.get_pixmap(clip=clip, dpi=72, alpha=False)
    except Exception:
        return (1.0, 1.0, 1.0)
    if pix.width < 1 or pix.height < 1:
        return (1.0, 1.0, 1.0)

    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
    colors = img.getcolors(maxcolors=1 << 20) or []
    total = sum(count for count, _rgb in colors) or 1
    colored = [(count, rgb) for count, rgb in colors if max(rgb) - min(rgb) >= 18]
    colored_px = sum(count for count, _rgb in colored)
    # 只有彩色底占绝对多数时才取彩色，否则一律白底
    if colored_px / total > 0.55:
        _count, rgb = max(colored, key=lambda item: item[0])
        return tuple(v / 255.0 for v in rgb)
    return (1.0, 1.0, 1.0)


# --------------------------------------------------------------------------
# 写回
# --------------------------------------------------------------------------
def _display_units(text: str) -> float:
    return sum(2.0 if ord(ch) > 0x2E80 else 1.0 for ch in text)


def _fit_size(text: str, font: fitz.Font | None, size: float, avail: float) -> float:
    """把字号缩到能单行塞进 avail 宽；缩到下限还放不下就返回下限并提示。"""
    if not text:
        return size
    current = size
    while current > MIN_FONT_SIZE:
        if font is not None:
            width = font.text_length(text, current)
        else:
            width = _display_units(text) * current * 0.5
        if width <= avail:
            return current
        current = round(current * 0.94, 2)
    return MIN_FONT_SIZE


def apply_text_map(
    src: str,
    dst: str,
    mapping: dict[str, str],
    *,
    password: str | None = None,
    font_file: str | None = None,
    width_slack: float = WIDTH_SLACK,
    baseline_ratio: float = BASELINE_RATIO,
    keep_color: bool = False,
    verify: bool = True,
    progress=None,
) -> dict:
    """把 {字段 key: 新文字} 写回 PDF，另存为 dst。

    两阶段执行，且只删文字层（images/graphics=NONE），公章不受影响。
    """
    if not os.path.isfile(src):
        raise FileNotFoundError(f"找不到 PDF：{src}")
    if os.path.normcase(os.path.abspath(src)) == os.path.normcase(os.path.abspath(dst)):
        raise ValueError("目标文件不能与原文件相同，请另存为新文件。")
    changes = {k: v for k, v in (mapping or {}).items() if isinstance(v, str) and v.strip()}
    if not changes:
        raise ValueError("没有需要写入的译文。")

    doc = fitz.open(src)
    report = {
        "source": os.path.abspath(src),
        "output": os.path.abspath(dst),
        "requested": len(changes),
        "replaced": 0,
        "missing_keys": [],
        "shrunk": [],
        "overflow": [],
        "drawings_before": 0,
        "drawings_after": 0,
        "graphics_preserved": False,
        "warnings": [],
    }

    try:
        if doc.needs_pass and not (password and doc.authenticate(password)):
            raise RuntimeError("PDF 已加密，请提供正确密码。")

        fields_by_key: dict[str, Field] = {}
        rotated_total = 0
        for page_no in range(len(doc)):
            page_fields, rotated = _extract_page_fields(doc[page_no], page_no)
            rotated_total += rotated
            for item in page_fields:
                fields_by_key[item.key] = item
        if rotated_total:
            report["warnings"].append(f"有 {rotated_total} 行旋转文字未参与替换（v1 不处理旋转）")

        targets: list[tuple[Field, str]] = []
        for key, text in changes.items():
            found = fields_by_key.get(key)
            if found is None:
                report["missing_keys"].append(key)
                continue
            targets.append((found, text.strip()))

        if not targets:
            raise ValueError("没有匹配到任何字段，请检查 key 是否来自同一次提取。")

        report["drawings_before"] = sum(len(doc[i].get_drawings()) for i in range(len(doc)))

        # ---- 阶段 1：全部擦除 ----
        by_page: dict[int, list[tuple[Field, str]]] = {}
        for found, text in targets:
            by_page.setdefault(found.page, []).append((found, text))

        for page_no, items in by_page.items():
            page = doc[page_no]
            for found, _text in items:
                pad = ERASE_PAD_RATIO * max(found.height, found.size)
                box = fitz.Rect(found.x0 - pad, found.y0 - pad, found.x1 + pad, found.y1 + pad) & page.rect
                if box.is_empty:
                    continue
                bg = _sample_bg(page, box)
                page.add_redact_annot(box, fill=bg)
            # 关键：只删命中文字，不动图片与矢量（公章保护）
            page.apply_redactions(
                images=fitz.PDF_REDACT_IMAGE_NONE,
                graphics=fitz.PDF_REDACT_LINE_ART_NONE,
                text=fitz.PDF_REDACT_TEXT_REMOVE,
            )

        # ---- 阶段 2：统一写入 ----
        font_cache: dict[str, fitz.Font | None] = {}
        for page_no, items in by_page.items():
            page = doc[page_no]
            for found, text in items:
                font_path = font_file or _resolve_font(found.font)[0]
                if font_path not in font_cache:
                    try:
                        font_cache[font_path] = fitz.Font(fontfile=font_path) if font_path else None
                    except Exception:
                        font_cache[font_path] = None
                font_obj = font_cache[font_path]

                avail = max(1.0, found.width * width_slack)
                size = _fit_size(text, font_obj, found.size, avail)
                if size < found.size - 0.05:
                    report["shrunk"].append({"key": found.key, "from": round(found.size, 1), "to": round(size, 1)})
                if font_obj is not None and font_obj.text_length(text, size) > avail * 1.02:
                    report["overflow"].append({"key": found.key, "text": text})

                baseline = found.y1 - baseline_ratio * size
                color = tuple(v / 255.0 for v in found.color) if keep_color else (0.0, 0.0, 0.0)
                text_kwargs = {"fontsize": size, "color": color, "render_mode": 0}
                if font_path:
                    text_kwargs.update(fontname="F0", fontfile=font_path)
                else:
                    # 系统里一个中文字体都没找到时退回 MuPDF 内置 CJK 字体
                    text_kwargs.update(fontname="china-s")
                try:
                    page.insert_text((found.x0, baseline), text, **text_kwargs)
                    report["replaced"] += 1
                except Exception as exc:
                    report["warnings"].append(f"{found.key} 写入失败：{type(exc).__name__}: {exc}")

                if progress:
                    progress(report["replaced"], len(targets), f"已写入 {report['replaced']}/{len(targets)}")

        report["drawings_after"] = sum(len(doc[i].get_drawings()) for i in range(len(doc)))

        tmp = os.path.abspath(dst) + ".tmp.pdf"
        doc.save(tmp, garbage=1, deflate=True)
    finally:
        doc.close()

    try:
        check = fitz.open(tmp)
        try:
            report["graphics_preserved"] = report["drawings_after"] >= report["drawings_before"]
            if verify and not report["graphics_preserved"]:
                os.remove(tmp)
                raise RuntimeError("校验未通过：矢量图形数量减少，可能误删公章，已放弃写入")
            if len(check) == 0:
                os.remove(tmp)
                raise RuntimeError("输出文件页数为 0，已放弃写入")
        finally:
            check.close()
        os.makedirs(os.path.dirname(os.path.abspath(dst)) or ".", exist_ok=True)
        replace_with_retry(tmp, dst)
    except Exception:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        raise

    return report


# --------------------------------------------------------------------------
# 查找替换 → 字段映射
# --------------------------------------------------------------------------
def build_mapping_by_replace(
    fields: list[Field],
    pairs: list[tuple[str, str]],
    *,
    contains: bool = False,
    limit: int = 0,
) -> tuple[dict[str, str], list[str]]:
    """把「查找→替换」规则套到已提取字段上，返回 (mapping, 未命中规则)。"""
    mapping: dict[str, str] = {}
    used: set[int] = set()
    unmatched: list[str] = []

    for old, new in pairs:
        old = (old or "").strip()
        if not old:
            continue
        hit = False
        for idx, item in enumerate(fields):
            if idx in used:
                continue
            source = item.text.strip()
            if (old in source) if contains else (source == old):
                mapping[item.key] = source.replace(old, new) if contains else new
                used.add(idx)
                hit = True
                if limit and len(mapping) >= limit:
                    break
        if not hit:
            unmatched.append(old)
    return mapping, unmatched


def _main(argv=None) -> int:
    import argparse

    parser = argparse.ArgumentParser(description="PDF 原位改字（字段级擦除+重写）")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_ext = sub.add_parser("extract", help="导出字段清单 JSON")
    p_ext.add_argument("pdf")
    p_ext.add_argument("-o", "--out", required=True)

    p_app = sub.add_parser("apply", help="按 JSON 映射写回")
    p_app.add_argument("pdf")
    p_app.add_argument("mapping", help="JSON：{key: 新文字}")
    p_app.add_argument("-o", "--out", required=True)

    args = parser.parse_args(argv)

    if args.cmd == "extract":
        fields = extract_fields(args.pdf)
        with open(args.out, "w", encoding="utf-8") as fh:
            json.dump(fields_to_dict(fields), fh, ensure_ascii=False, indent=2)
        print(f"字段 {len(fields)} 条 → {args.out}")
        return 0

    with open(args.mapping, "r", encoding="utf-8") as fh:
        mapping = json.load(fh)
    report = apply_text_map(args.pdf, args.out, mapping)
    print(
        f"替换 {report['replaced']}/{report['requested']}，缩字号 {len(report['shrunk'])}，"
        f"溢出 {len(report['overflow'])}，图形保留={report['graphics_preserved']}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(_main())
