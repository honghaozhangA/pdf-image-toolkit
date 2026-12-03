"""把文件夹版打包成可直接发给朋友的 zip。"""
from __future__ import annotations

import os
import zipfile

BASE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE, "dist", "pdf2img_fast")
ZIP_PATH = os.path.join(BASE, "dist", "pdf2img_fast_v1.zip")

README = """使用说明
========
1. 解压到任意文件夹。
2. 进入 pdf2img_fast 文件夹，双击 pdf2img_fast.exe。
3. 添加 PDF（可多选），也可直接把 PDF 拖进窗口，松开即加入列表；重复文件自动跳过。
   然后设置输出目录/DPI，点「开始转换」。
   - 输出目录默认是桌面
   - 勾选「输出到源 PDF 所在目录」则每个 PDF 输出到自身文件夹
   - 默认 300 DPI：150 屏幕用，300 打印/存档，600 更清晰但文件大
   - 去水印只删除命中的文字，不会删公章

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
