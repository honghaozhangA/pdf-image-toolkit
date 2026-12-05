"""PDF 字体名 → Word 可识别字体名映射。

PDF 里的字体名形如 ``ABCDEE+SimSun``：前 6 位是子集前缀，必须剥掉。
映射不到时按字形分类兜底，并把每次替换记进报告的 font_substitutions，
让用户一眼看到哪几页可能跑版（见 PDF-EXTENSION-SPEC.md §5.4）。
"""
from __future__ import annotations

import re

__all__ = [
    "clean_font_name",
    "map_font",
    "looks_bold",
    "looks_italic",
    "FontChoice",
    "font_file",
    "measure_text",
]

# (latin 名, eastAsia 名)
FontChoice = tuple[str, str]

_DEFAULT = ("Arial", "宋体")

# key 为 clean 后的小写去空格/连字符形式
_TABLE: dict[str, FontChoice] = {
    # 中文
    "simsun": ("SimSun", "宋体"),
    "songti": ("SimSun", "宋体"),
    "nsimsun": ("SimSun", "宋体"),
    "stsong": ("SimSun", "宋体"),
    "song": ("SimSun", "宋体"),
    "宋体": ("SimSun", "宋体"),
    "simhei": ("SimHei", "黑体"),
    "heiti": ("SimHei", "黑体"),
    "sthei": ("SimHei", "黑体"),
    "hei": ("SimHei", "黑体"),
    "黑体": ("SimHei", "黑体"),
    "microsoftyahei": ("Microsoft YaHei", "微软雅黑"),
    "msyh": ("Microsoft YaHei", "微软雅黑"),
    "yahei": ("Microsoft YaHei", "微软雅黑"),
    "微软雅黑": ("Microsoft YaHei", "微软雅黑"),
    "kaiti": ("KaiTi", "楷体"),
    "simkai": ("KaiTi", "楷体"),
    "kai": ("KaiTi", "楷体"),
    "楷体": ("KaiTi", "楷体"),
    "fangsong": ("FangSong", "仿宋"),
    "simfang": ("FangSong", "仿宋"),
    "fang": ("FangSong", "仿宋"),
    "仿宋": ("FangSong", "仿宋"),
    "dengxian": ("DengXian", "等线"),
    "等线": ("DengXian", "等线"),
    "pingfangsc": ("PingFang SC", "苹方-简"),
    "hiraginosansgb": ("Microsoft YaHei", "微软雅黑"),
    "notosanscjk": ("Microsoft YaHei", "微软雅黑"),
    "sourcehansans": ("Microsoft YaHei", "微软雅黑"),
    "simsun-extb": ("SimSun", "宋体"),
    # 拉丁
    "arial": ("Arial", "宋体"),
    "helvetica": ("Arial", "宋体"),
    "helveticaneue": ("Arial", "宋体"),
    "timesnewroman": ("Times New Roman", "宋体"),
    "times": ("Times New Roman", "宋体"),
    "timesroman": ("Times New Roman", "宋体"),
    "couriernew": ("Courier New", "宋体"),
    "courier": ("Courier New", "宋体"),
    "calibri": ("Calibri", "宋体"),
    "cambria": ("Cambria", "宋体"),
    "verdana": ("Verdana", "宋体"),
    "tahoma": ("Tahoma", "宋体"),
    "segoeui": ("Segoe UI", "宋体"),
    "georgia": ("Georgia", "宋体"),
    "garamond": ("Garamond", "宋体"),
    "centurygothic": ("Century Gothic", "宋体"),
    "palatino": ("Palatino Linotype", "宋体"),
    "bookantiqua": ("Book Antiqua", "宋体"),
}

# 字体名里出现这些片段就认为需要加粗/倾斜
_BOLD_HINTS = ("bold", "heavy", "black", "semibold", "demibold", "extrabold")
_ITALIC_HINTS = ("italic", "oblique", "kursiv")

_SUBSET_PREFIX = re.compile(r"^[A-Z]{6}\+")

_SERIF_HINTS = ("song", "ming", "serif", "times", "georgia", "book", "garamond", "palatino")
_SANS_HINTS = ("hei", "yahei", "sans", "arial", "helvetica", "gothic", "verdana", "tahoma")
_KAI_HINTS = ("kai", "楷")
_FANG_HINTS = ("fang", "仿宋")


def clean_font_name(raw: str) -> str:
    """剥掉子集前缀并规范化空白，例如 ``ABCDEE+SimSun`` → ``SimSun``。"""
    if not raw:
        return ""
    name = _SUBSET_PREFIX.sub("", raw.strip())
    # 部分 PDF 用逗号分隔附加信息，如 "SimSun,Bold"
    name = name.split(",")[0].strip()
    return name


def _norm(name: str) -> str:
    return re.sub(r"[\s\-_]+", "", name).lower()


def looks_bold(raw: str) -> bool:
    low = (raw or "").lower()
    return any(h in low for h in _BOLD_HINTS)


def looks_italic(raw: str) -> bool:
    low = (raw or "").lower()
    return any(h in low for h in _ITALIC_HINTS)


def map_font(raw: str, *, default: FontChoice = _DEFAULT) -> FontChoice:
    """返回 (latin 名, eastAsia 名)。

    命中顺序：精确表 → 关键字分类（楷/仿宋/衬线/无衬线）→ 默认。
    """
    cleaned = clean_font_name(raw)
    if not cleaned:
        return default

    key = _norm(cleaned)
    if key in _TABLE:
        return _TABLE[key]

    # 去掉 Bold/Italic 之类的样式词再试一次
    stripped = key
    for hint in _BOLD_HINTS + _ITALIC_HINTS:
        stripped = stripped.replace(hint, "")
    if stripped and stripped in _TABLE:
        return _TABLE[stripped]

    low = cleaned.lower()
    if any(h in low for h in _KAI_HINTS) or any(h in cleaned for h in _KAI_HINTS):
        return ("KaiTi", "楷体")
    if any(h in low for h in _FANG_HINTS) or any(h in cleaned for h in _FANG_HINTS):
        return ("FangSong", "仿宋")
    if any(h in low for h in _SERIF_HINTS):
        return ("Times New Roman", "宋体")
    if any(h in low for h in _SANS_HINTS):
        return ("Arial", "黑体")
    return default


# --------------------------------------------------------------------------
# 量字宽：决定 Word 文本框要开多宽才不会自己折行
# --------------------------------------------------------------------------
# docx 字体名（小写去空格）→ Windows 字体文件名候选
_FONT_FILES: dict[str, tuple[str, ...]] = {
    "simsun": ("simsun.ttc",),
    "宋体": ("simsun.ttc",),
    "simhei": ("simhei.ttf",),
    "黑体": ("simhei.ttf",),
    "microsoftyahei": ("msyh.ttc", "msyh.ttf"),
    "微软雅黑": ("msyh.ttc", "msyh.ttf"),
    "kaiti": ("simkai.ttf",),
    "楷体": ("simkai.ttf",),
    "fangsong": ("simfang.ttf",),
    "仿宋": ("simfang.ttf",),
    "dengxian": ("Deng.ttf",),
    "等线": ("Deng.ttf",),
    "arial": ("arial.ttf",),
    "timesnewroman": ("times.ttf",),
    "couriernew": ("cour.ttf",),
    "calibri": ("calibri.ttf",),
    "cambria": ("cambria.ttc", "cambria.ttf"),
    "verdana": ("verdana.ttf",),
    "tahoma": ("tahoma.ttf",),
    "segoeui": ("segoeui.ttf",),
    "georgia": ("georgia.ttf",),
    "palatinolinotype": ("pala.ttf",),
    "bookantiqua": ("BKANT.TTF",),
}

_FALLBACK_CJK = ("simsun.ttc", "msyh.ttc", "simhei.ttf")
_FALLBACK_LATIN = ("arial.ttf", "segoeui.ttf", "times.ttf")

_font_dir: str | None = None
_font_cache: dict[str, object] = {}
_missing: set[str] = set()


def _win_font_dir() -> str:
    global _font_dir
    if _font_dir is None:
        import os

        _font_dir = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    return _font_dir


def font_file(name: str, *, cjk: bool = False) -> str | None:
    """把 docx 字体名解析成磁盘上的字体文件，找不到返回 None。"""
    import os

    key = _norm(name or "")
    candidates = list(_FONT_FILES.get(key, ()))
    if not candidates:
        candidates = list(_FALLBACK_CJK if cjk else _FALLBACK_LATIN)
    for fname in candidates:
        path = os.path.join(_win_font_dir(), fname)
        if os.path.isfile(path):
            return path
    return None


def _load_face(path: str):
    """加载字体度量对象并缓存；fitz 优先，PIL 兜底，都失败返回 None。"""
    if path in _font_cache:
        return _font_cache[path]
    if path in _missing:
        return None
    face = None
    try:
        import fitz

        face = ("fitz", fitz.Font(fontfile=path))
    except Exception:
        try:
            from PIL import ImageFont

            face = ("pil", ImageFont.truetype(path, 1000))
        except Exception:
            face = None
    if face is None:
        _missing.add(path)
    _font_cache[path] = face
    return face


def _is_cjk(ch: str) -> bool:
    code = ord(ch)
    return (
        0x2E80 <= code <= 0x9FFF
        or 0xF900 <= code <= 0xFAFF
        or 0xFF00 <= code <= 0xFFEF
        or 0x3000 <= code <= 0x303F
    )


def measure_text(text: str, latin: str, east: str, size_pt: float) -> float | None:
    """按目标字体量出 text 在 size_pt 下的自然宽度（pt）。

    Word 默认不开字距调整，而 PDF 的 span 宽度通常含 kerning（更窄）；
    直接拿 PDF 宽度当框宽，Word 一渲染就多出零点几毫米，于是折行。
    所以框宽要取「PDF 宽度」和「目标字体自然宽度」的较大者。
    量不出来时返回 None，由调用方退回保守估算。
    """
    if not text:
        return 0.0
    total = 0.0
    measured_any = False

    # 按 CJK / 非 CJK 切段，分别用 eastAsia 与 latin 字体量
    for run, cjk in _runs(text):
        path = font_file(east if cjk else latin, cjk=cjk)
        face = _load_face(path) if path else None
        if face is None:
            return None
        kind, obj = face
        try:
            if kind == "fitz":
                total += obj.text_length(run, size_pt)
            else:
                total += obj.getlength(run) * size_pt / 1000.0
        except Exception:
            return None
        measured_any = True

    return total if measured_any else None


def _runs(text: str):
    """按字符类别切段，产出 (片段, 是否为 CJK)。"""
    if not text:
        return
    buf: list[str] = []
    state = _is_cjk(text[0])
    for ch in text:
        cur = _is_cjk(ch)
        if cur == state:
            buf.append(ch)
        else:
            yield "".join(buf), state
            buf = [ch]
            state = cur
    if buf:
        yield "".join(buf), state
