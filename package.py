"""把文件夹版打包成可直接发给朋友的 zip。"""
from __future__ import annotations

import os
import zipfile

BASE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE, "dist", "pdf2img_fast")
ZIP_PATH = os.path.join(BASE, "dist", "pdf2img_toolkit.zip")

README = """使用说明
========
1. 解压到任意文件夹。
2. 进入 pdf2img_fast 文件夹，双击 pdf2img_fast.exe。
3. 窗口顶部有四个页签：

【转图片】
   添加 PDF（可多选，也可直接拖进窗口），设输出目录/DPI，点「开始转换」。
   - 输出目录默认是桌面
   - 勾选「输出到源 PDF 所在目录」则每个 PDF 输出到自身文件夹
   - 默认 300 DPI：150 屏幕用，300 打印/存档，600 更清晰但文件大
   - 去水印只删除命中的文字，不会删公章

【转 Word】
   添加 PDF 后点「开始转换」，产出 .docx 与同名 .report.json。
   - 结果是「版式锁定」的：位置与原件一致，但改字不会自动换行重排
   - 扫描件（没有文字层）会被拦下提示，不会产出空文档
   - 有边框的表格会转成真正的 Word 表格

【插入签名/盖章】
   选 PDF、选图片（白底自动去背），在页面上点一下落图，拖动移动、滚轮缩放、右键删除。
   - 原文件不会被改动，自动生成 .bak 备份，校验通过才保存副本
   - 支持任意角度、不透明度、九宫格锚点、复制到所有页、批量套用、骑缝章

【原位改字】
   选 PDF → 提取文字字段 → 双击行改译文 → 生成 PDF（另存）。
   - 只删文字层，公章与图形不动
   - 中文单行不换行，放不下会自动缩字号

运行环境：Windows 64 位，无需安装 Python 或其他依赖。
如 Windows Defender 提示风险，选「更多信息」→「仍要运行」。
"""


def main() -> None:
    if not os.path.isdir(SRC):
        raise SystemExit(f"找不到文件夹版：{SRC}")

    with zipfile.ZipFile(ZIP_PATH, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as z:
        for root, _, files in os.walk(SRC):
            for name in files:
                if name.endswith("result.txt"):
                    continue
                full = os.path.join(root, name)
                rel = os.path.relpath(full, SRC).replace("\\", "/")
                z.write(full, "pdf2img_fast/" + rel)
        z.writestr("README.txt", README.encode("utf-8"))

    with zipfile.ZipFile(ZIP_PATH) as z:
        names = z.namelist()
    print("zip:", ZIP_PATH)
    print("size: %.1f MB" % (os.path.getsize(ZIP_PATH) / 1024 / 1024))
    print("entries:", len(names))
    print("top-level:", sorted({n.split("/")[0] for n in names}))


if __name__ == "__main__":
    main()
