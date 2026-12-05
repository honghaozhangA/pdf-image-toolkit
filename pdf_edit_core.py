"""PDF 叠加式编辑引擎（PDF-EXTENSION-SPEC.md §6）。

设计前提：日常需求是**插图片、插签名、插章**，不是改字。
因此只在页面上新增 XObject（``insert_image`` 压进内容流末尾），
既有文字与矢量公章一个字节都不动 —— 风险从「不可逆损坏」降到「趋零」。

配套硬性安全机制（§6.7）：
1. 源文件只读，先 ``copy2`` 出 ``.bak``；
2. 结果写到临时文件，保存后重新打开做四项校验；
3. 校验全过才 ``os.replace`` 落到目标；失败恢复备份、不留半截文件。
"""
from __future__ import annotations

import hashlib
import io
import math
import os
import shutil
import time
from dataclasses import dataclass, field

import fitz
from PIL import Image, ImageChops, ImageFilter

from safe_io import replace_with_retry

__all__ = [
    "Overlay",
    "EditReport",
    "ANCHORS",
    "mm_to_pt",
    "pt_to_mm",
    "prepare_image",
    "overlay_rect",
    "apply_overlays",
    "apply_overlays_batch",
    "split_seal",
    "apply_perforation_seal",
    "merge_pdfs",
    "split_pdf",
    "rotate_pages",
    "delete_pages",
    "extract_pages",
    "get_page_size",
    "render_page_image",
]

MM_PER_INCH = 25.4
# 印章常用尺寸参考（mm）
SEAL_SIZES_MM = {"小圆章 40": (40, 40), "方章 40": (40, 40), "合同章 45": (45, 45), "签名": (40, 18)}

ANCHORS = (
    "top-left",
    "top-center",
    "top-right",
    "middle-left",
    "center",
    "middle-right",
    "bottom-left",
    "bottom-center",
    "bottom-right",
    "point",
)

ANCHOR_LABELS = {
    "top-left": "左上",
    "top-center": "上中",
    "top-right": "右上",
    "middle-left": "左中",
    "center": "居中",
    "middle-right": "右中",
    "bottom-left": "左下",
    "bottom-center": "下中",
    "bottom-right": "右下",
    "point": "点选位置",
}

WHITE_THRESHOLD = 240


def mm_to_pt(mm: float) -> float:
    return float(mm) * 72.0 / MM_PER_INCH


def pt_to_mm(pt: float) -> float:
    return float(pt) * MM_PER_INCH / 72.0


@dataclass
class Overlay:
    """一张待叠加的图（图片/签名/印章）。

    坐标语义：
    - anchor 为九宫格时，x/y 不使用，位置由 anchor + margin 决定；
    - anchor 为 "point" 时，图以 (x, y) 为中心放置（画布点选）。
    """

    path: str = ""
    page: int = 0                 # 0-based
    all_pages: bool = False
    anchor: str = "center"
    x: float = 0.0
    y: float = 0.0
    margin_x: float = 24.0        # pt
    margin_y: float = 24.0
    width: float = 100.0          # pt，显示宽度（与像素无关）
    height: float = 100.0
    rotation: float = 0.0         # 顺时针角度
    opacity: float = 1.0
    remove_white: bool = False
    keep_aspect: bool = True
    stream: bytes | None = None   # 预处理好的 PNG（骑缝章等内部使用）
    label: str = ""


@dataclass
class EditReport:
    source: str = ""
    output: str = ""
    backup: str = ""
    pages: int = 0
    inserted: int = 0
    verified: bool = False
    checks: dict = field(default_factory=dict)
    notes: list[str] = field(default_factory=list)
    failed_pages: list[dict] = field(default_factory=list)
    elapsed_ms: int = 0

    def as_dict(self) -> dict:
        return {
            "source": self.source,
            "output": self.output,
            "backup": self.backup,
            "pages": self.pages,
            "inserted": self.inserted,
            "verified": self.verified,
            "checks": self.checks,
            "notes": self.notes,
            "failed_pages": self.failed_pages,
            "elapsed_ms": self.elapsed_ms,
        }


# --------------------------------------------------------------------------
# 图片预处理（Pillow）：去背 / 旋转 / 透明度
# --------------------------------------------------------------------------
def _remove_white(img: Image.Image, threshold: int = WHITE_THRESHOLD) -> Image.Image:
    """白底签名去背：近白像素转透明 + 边缘羽化。

    签名图就是白纸黑字，阈值足够；不上 AI 抠图（只会引入毛刺和新依赖）。
    """
    rgba = img.convert("RGBA")
    rgb = rgba.convert("RGB")
    luma = rgb.convert("L")
    mask = luma.point(lambda v: 0 if v >= threshold else 255)
    # multiply(alpha, mask) 等价于取最小值，但走 C 层，大图也不卡
    combined = ImageChops.multiply(rgba.getchannel("A"), mask)
    # 1px 羽化，边缘不出现硬锯齿
    combined = combined.filter(ImageFilter.GaussianBlur(0.6))
    rgba.putalpha(combined)
    return rgba


def _apply_opacity(img: Image.Image, opacity: float) -> Image.Image:
    if opacity >= 0.999:
        return img
    factor = max(0.0, min(1.0, float(opacity)))
    alpha = img.getchannel("A").point(lambda v: int(round(v * factor)))
    out = img.copy()
    out.putalpha(alpha)
    return out


def prepare_image(overlay: Overlay) -> tuple[bytes, float, float]:
    """返回 (PNG 字节, 显示宽 pt, 显示高 pt)。

    旋转用 Pillow 预旋转（insert_image 只接受 0/90/180/270），
    旋转后显示尺寸按外接矩形放大，避免图被压扁。
    """
    if overlay.stream is not None:
        return overlay.stream, overlay.width, overlay.height

    if not overlay.path or not os.path.isfile(overlay.path):
        raise FileNotFoundError(f"找不到图片：{overlay.path}")

    img = Image.open(overlay.path).convert("RGBA")
    if overlay.remove_white:
        img = _remove_white(img)

    width, height = overlay.width, overlay.height
    angle = float(overlay.rotation or 0.0) % 360.0

    if angle > 0.01:
        # PIL 逆时针为正；界面上的角度定义为顺时针，故取负号（符号写在一处，不散落）
        img = img.rotate(-angle, expand=True, resample=Image.BICUBIC)
        rad = math.radians(angle)
        cos_v, sin_v = abs(math.cos(rad)), abs(math.sin(rad))
        width, height = width * cos_v + height * sin_v, width * sin_v + height * cos_v
    elif overlay.keep_aspect:
        # 以给定宽高为准，但按图片比例修正，防止拉伸变形
        src_ratio = img.width / max(img.height, 1)
        if width <= 0 and height <= 0:
            width, height = img.width * 72.0 / 96.0, img.height * 72.0 / 96.0
        elif width <= 0:
            width = height * src_ratio
        else:
            height = width / max(src_ratio, 1e-6)

    img = _apply_opacity(img, overlay.opacity)

    buf = io.BytesIO()
    img.save(buf, "PNG")  # 必须 PNG，JPG 会丢 alpha 把正文盖白
    return buf.getvalue(), max(1.0, width), max(1.0, height)


def overlay_rect(page_w: float, page_h: float, overlay: Overlay, disp_w: float, disp_h: float) -> fitz.Rect:
    """按锚点/边距算出显示矩形（pt，原点页面左上角）。"""
    anchor = overlay.anchor if overlay.anchor in ANCHORS else "center"
    if anchor == "point":
        cx, cy = overlay.x, overlay.y
        return fitz.Rect(cx - disp_w / 2, cy - disp_h / 2, cx + disp_w / 2, cy + disp_h / 2)

    mx, my = overlay.margin_x, overlay.margin_y
    if "left" in anchor:
        x0 = mx
    elif "right" in anchor:
        x0 = page_w - mx - disp_w
    else:
        x0 = (page_w - disp_w) / 2

    if "top" in anchor:
        y0 = my
    elif "bottom" in anchor:
        y0 = page_h - my - disp_h
    else:
        y0 = (page_h - disp_h) / 2

    return fitz.Rect(x0, y0, x0 + disp_w, y0 + disp_h)


# --------------------------------------------------------------------------
# 校验
# --------------------------------------------------------------------------
def _fingerprint(page: fitz.Page) -> dict:
    text = page.get_text() or ""
    return {
        "text_sha": hashlib.sha256(text.encode("utf-8")).hexdigest(),
        "drawings": len(page.get_drawings()),
        "images": len(page.get_images(full=True)),
    }


def _verify(before: list[dict], after_doc, expected: dict[int, int]) -> tuple[bool, dict, list[str]]:
    """四项校验：页数、文字指纹、矢量数、图片数。

    图片这一项刻意写成「不少于」而不是「等于」：不少 PDF（含 PyMuPDF 自己生成的）
    多页共用同一个 /Resources 字典，往某页插图会让其余页的资源表也出现该图片对象，
    但那些页的内容流并不引用它，画面上不会多出东西。用等号会把这种正常情况误判成
    「校验未通过」而拒绝保存，所以这里改成下界判定，并把共享资源的事实写进报告备注。
    """
    checks = {
        "page_count": False,
        "text_unchanged": False,
        "drawings_preserved": False,
        "images_added": False,
    }
    notes: list[str] = []
    if len(after_doc) != len(before):
        return False, checks, notes
    checks["page_count"] = True

    text_ok = True
    drawings_ok = True
    images_ok = True
    leaked: list[int] = []
    for idx, base in enumerate(before):
        now = _fingerprint(after_doc[idx])
        want = expected.get(idx, 0)
        if now["text_sha"] != base["text_sha"]:
            text_ok = False
        if now["drawings"] < base["drawings"]:
            drawings_ok = False
        if now["images"] < base["images"] + want:
            images_ok = False
        elif want == 0 and now["images"] > base["images"]:
            leaked.append(idx + 1)
    checks["text_unchanged"] = text_ok
    checks["drawings_preserved"] = drawings_ok
    checks["images_added"] = images_ok
    if leaked:
        notes.append(
            "该 PDF 多页共用同一套资源字典，插入的图片对象也出现在第 "
            + "、".join(str(n) for n in leaked[:6])
            + (" 等" if len(leaked) > 6 else "")
            + " 页的资源表里；这些页并未引用它，画面不变"
        )
    return all(checks.values()), checks, notes


# --------------------------------------------------------------------------
# 主流程
# --------------------------------------------------------------------------
def apply_overlays(
    src: str,
    overlays: list[Overlay],
    dst: str | None = None,
    *,
    backup: bool = True,
    verify: bool = True,
    password: str | None = None,
    progress=None,
) -> EditReport:
    """在 PDF 上叠加图片/签名/印章，另存为副本。

    绝不覆盖原文件（spec D7）：dst 默认是 ``<原名>_edited.pdf``，
    dst 与 src 相同时直接拒绝。
    """
    started = time.perf_counter()
    if not os.path.isfile(src):
        raise FileNotFoundError(f"找不到 PDF：{src}")
    if not overlays:
        raise ValueError("没有要插入的图片。")

    abs_src = os.path.abspath(src)
    abs_dst = os.path.abspath(dst or (os.path.splitext(abs_src)[0] + "_edited.pdf"))
    if os.path.normcase(abs_src) == os.path.normcase(abs_dst):
        raise ValueError("目标文件不能与原文件相同，请另存为副本。")

    report = EditReport(source=abs_src, output=abs_dst)

    # 1) 备份原件
    if backup:
        bak = abs_src + ".bak"
        if not os.path.exists(bak):
            shutil.copy2(abs_src, bak)
        report.backup = bak

    doc = fitz.open(abs_src)
    if doc.needs_pass:
        if not password or not doc.authenticate(password):
            doc.close()
            raise RuntimeError("PDF 已加密，请提供正确密码。")

    try:
        before = [_fingerprint(page) for page in doc]
        report.pages = len(doc)
        expected: dict[int, int] = {}

        # 2) 预处理去重：同一文件+参数只处理一次
        cache: dict[tuple, tuple[bytes, float, float]] = {}

        for idx, overlay in enumerate(overlays):
            targets = list(range(len(doc))) if overlay.all_pages else [int(overlay.page)]
            key = (
                overlay.path,
                round(overlay.rotation, 2),
                round(overlay.opacity, 3),
                overlay.remove_white,
                round(overlay.width, 2),
                round(overlay.height, 2),
                overlay.keep_aspect,
                id(overlay.stream) if overlay.stream is not None else None,
            )
            if key not in cache:
                cache[key] = prepare_image(overlay)
            png, disp_w, disp_h = cache[key]

            for page_no in targets:
                if page_no < 0 or page_no >= len(doc):
                    report.notes.append(f"第 {idx + 1} 张图的目标页 {page_no + 1} 超出范围，已跳过")
                    continue
                page = doc[page_no]
                rect = overlay_rect(page.rect.width, page.rect.height, overlay, disp_w, disp_h)
                try:
                    page.insert_image(rect, stream=png, overlay=True)
                except Exception as exc:
                    report.failed_pages.append({"page": page_no + 1, "error": f"{type(exc).__name__}: {exc}"})
                    continue
                expected[page_no] = expected.get(page_no, 0) + 1
                report.inserted += 1

            if progress:
                progress(idx + 1, len(overlays), f"已放入 {idx + 1}/{len(overlays)} 张图")

        # 3) 先写临时文件，校验通过才替换
        tmp = abs_dst + ".tmp.pdf"
        # garbage=1 只做压缩不做去重：去重会改变图片对象计数，让校验失真
        doc.save(tmp, garbage=1, deflate=True)
    finally:
        doc.close()

    try:
        if verify:
            check_doc = fitz.open(tmp)
            try:
                ok, checks, verify_notes = _verify(before, check_doc, expected)
            finally:
                check_doc.close()
            report.checks = checks
            report.verified = ok
            report.notes.extend(verify_notes)
            if not ok:
                os.remove(tmp)
                raise RuntimeError(
                    "校验未通过，已放弃写入（原件与备份均未改动）："
                    + ", ".join(name for name, passed in checks.items() if not passed)
                )
        else:
            report.verified = False
            report.notes.append("已跳过校验（verify=False）")

        os.makedirs(os.path.dirname(abs_dst) or ".", exist_ok=True)
        replace_with_retry(tmp, abs_dst)
    except Exception:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except OSError:
                pass
        raise
    finally:
        report.elapsed_ms = int((time.perf_counter() - started) * 1000)

    return report


def apply_overlays_batch(
    files: list[str],
    overlays: list[Overlay],
    out_dir: str | None = None,
    *,
    progress=None,
    cancel_flag=None,
    backup: bool = True,
) -> list[EditReport]:
    """批量套用同一组印章配置，逐文件独立事务（一个失败不影响其余）。"""
    reports: list[EditReport] = []
    total = len(files)
    for idx, path in enumerate(files):
        if cancel_flag and cancel_flag():
            break
        base = os.path.splitext(os.path.basename(path))[0]
        dst = os.path.join(out_dir, base + "_edited.pdf") if out_dir else None
        if progress:
            progress(idx, total, f"处理 {os.path.basename(path)}")
        try:
            reports.append(apply_overlays(path, overlays, dst, backup=backup))
        except Exception as exc:
            failed = EditReport(source=os.path.abspath(path))
            failed.notes.append(f"{type(exc).__name__}: {exc}")
            reports.append(failed)
    return reports


# --------------------------------------------------------------------------
# 骑缝章
# --------------------------------------------------------------------------
def split_seal(seal_path: str, parts: int, *, remove_white: bool = True) -> list[bytes]:
    """把印章图按宽度均分成 parts 份，供逐页贴合成骑缝章。"""
    if parts < 2:
        raise ValueError("骑缝章至少要切 2 份")
    img = Image.open(seal_path).convert("RGBA")
    if remove_white:
        img = _remove_white(img)
    width, height = img.size
    step = width / parts
    out: list[bytes] = []
    for i in range(parts):
        left = int(round(i * step))
        right = int(round((i + 1) * step)) if i < parts - 1 else width
        piece = img.crop((left, 0, max(right, left + 1), height))
        buf = io.BytesIO()
        piece.save(buf, "PNG")
        out.append(buf.getvalue())
    return out


def apply_perforation_seal(
    src: str,
    dst: str,
    seal_path: str,
    pages: list[int],
    *,
    height_pt: float = 85.0,
    margin_x_pt: float = 8.0,
    y_pt: float | None = None,
    edge: str = "right",
    remove_white: bool = True,
    opacity: float = 1.0,
    verify: bool = True,
) -> EditReport:
    """骑缝章：按 pages 顺序把切好的 n 份贴到各页边缘。

    奇数页/偶数页要做镜像（双边骑缝），这里按 pages 列表顺序镜像。
    自动判定章纹是否连贯不可靠，界面需提供拼接预览让人眼确认。
    """
    if len(pages) < 2:
        raise ValueError("骑缝章至少需要 2 页")
    pieces = split_seal(seal_path, len(pages), remove_white=remove_white)

    with Image.open(seal_path) as im:
        src_w, src_h = im.size
    piece_w_pt = height_pt * (src_w / max(src_h, 1)) / len(pages)

    overlays: list[Overlay] = []
    for order, page_no in enumerate(pages):
        overlays.append(
            Overlay(
                page=int(page_no),
                anchor="point",
                x=0.0,
                y=0.0,
                width=piece_w_pt,
                height=height_pt,
                rotation=0.0,
                opacity=opacity,
                keep_aspect=False,
                stream=pieces[order],
                label=f"骑缝章 {order + 1}/{len(pages)}",
            )
        )

    # 用页面实际尺寸回填 x/y（靠左或靠右，奇偶镜像）
    doc = fitz.open(src)
    try:
        for order, ov in enumerate(overlays):
            page = doc[ov.page]
            mirror = (order % 2 == 1)
            right_side = (edge == "right") != mirror
            ov.x = (page.rect.width - margin_x_pt - ov.width / 2) if right_side else (margin_x_pt + ov.width / 2)
            ov.y = (y_pt if y_pt is not None else page.rect.height / 2)
    finally:
        doc.close()

    return apply_overlays(src, overlays, dst, verify=verify)


# --------------------------------------------------------------------------
# 页面操作
# --------------------------------------------------------------------------
def _open_checked(path: str, password: str | None = None) -> fitz.Document:
    if not os.path.isfile(path):
        raise FileNotFoundError(f"找不到 PDF：{path}")
    doc = fitz.open(path)
    if doc.needs_pass and not (password and doc.authenticate(password)):
        doc.close()
        raise RuntimeError("PDF 已加密，请提供正确密码。")
    return doc


def merge_pdfs(paths: list[str], dst: str) -> str:
    if not paths:
        raise ValueError("没有待合并的 PDF")
    out = fitz.open()
    try:
        for path in paths:
            src = _open_checked(path)
            try:
                out.insert_pdf(src)
            finally:
                src.close()
        os.makedirs(os.path.dirname(os.path.abspath(dst)) or ".", exist_ok=True)
        out.save(dst, garbage=3, deflate=True)
    finally:
        out.close()
    return dst


def split_pdf(src: str, dst_dir: str, ranges: list[tuple[int, int]] | None = None) -> list[str]:
    """按页范围拆分；ranges 为 1-based 闭区间列表，None 表示每页一个文件。"""
    os.makedirs(dst_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(src))[0]
    doc = _open_checked(src)
    outputs: list[str] = []
    try:
        total = len(doc)
        spans = ranges or [(i + 1, i + 1) for i in range(total)]
        for idx, (start, end) in enumerate(spans, start=1):
            start = max(1, int(start))
            end = min(total, int(end))
            if start > end:
                continue
            part = fitz.open()
            try:
                part.insert_pdf(doc, from_page=start - 1, to_page=end - 1)
                out = os.path.join(dst_dir, f"{base}_p{start}-{end}.pdf" if start != end else f"{base}_p{start:03d}.pdf")
                part.save(out, garbage=3, deflate=True)
                outputs.append(out)
            finally:
                part.close()
    finally:
        doc.close()
    return outputs


def rotate_pages(src: str, dst: str, pages: list[int], angle: int = 90) -> str:
    doc = _open_checked(src)
    try:
        for page_no in pages:
            if 0 <= page_no < len(doc):
                page = doc[page_no]
                page.set_rotation((page.rotation + int(angle)) % 360)
        doc.save(dst, garbage=3, deflate=True)
    finally:
        doc.close()
    return dst


def delete_pages(src: str, dst: str, pages: list[int]) -> str:
    doc = _open_checked(src)
    try:
        for page_no in sorted(set(pages), reverse=True):
            if 0 <= page_no < len(doc):
                doc.delete_page(page_no)
        if len(doc) == 0:
            raise ValueError("不能删除全部页面")
        doc.save(dst, garbage=3, deflate=True)
    finally:
        doc.close()
    return dst


def extract_pages(src: str, dst: str, pages: list[int]) -> str:
    src_doc = _open_checked(src)
    out = fitz.open()
    try:
        for page_no in pages:
            if 0 <= page_no < len(src_doc):
                out.insert_pdf(src_doc, from_page=page_no, to_page=page_no)
        if len(out) == 0:
            raise ValueError("没有可提取的页面")
        out.save(dst, garbage=3, deflate=True)
    finally:
        out.close()
        src_doc.close()
    return dst


# --------------------------------------------------------------------------
# 预览渲染（GUI 用）
# --------------------------------------------------------------------------
def get_page_size(path: str, page_no: int = 0, password: str | None = None) -> tuple[float, float]:
    """返回某页的 (宽, 高)，单位 pt。"""
    doc = _open_checked(path, password)
    try:
        page = doc[max(0, min(page_no, len(doc) - 1))]
        return page.rect.width, page.rect.height
    finally:
        doc.close()


def render_page_image(path: str, page_no: int, max_px: int = 1200) -> Image.Image:
    """把一页渲染成 PIL 图，用于画布预览（按最长边限制像素，避免卡顿）。"""
    doc = _open_checked(path)
    try:
        page = doc[max(0, min(page_no, len(doc) - 1))]
        rect = page.rect
        scale = min(max_px / max(rect.width, 1), max_px / max(rect.height, 1))
        dpi = max(40, int(72 * scale))
        pix = page.get_pixmap(dpi=dpi, annots=True, alpha=False)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        if max(img.size) > max_px:
            # dpi 有下限（40），小尺寸页会略超限，这里再补一次缩放到严格上限
            ratio = max_px / max(img.size)
            img = img.resize(
                (max(1, int(img.width * ratio)), max(1, int(img.height * ratio))),
                Image.LANCZOS,
            )
        return img
    finally:
        doc.close()
