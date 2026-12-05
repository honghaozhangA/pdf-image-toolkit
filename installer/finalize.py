"""把 PyInstaller 产物改成中文交付名。

放成独立脚本的原因：cmd 批处理读 UTF-8 中文会乱码，路径一旦带中文
`del` / `move` 就会失败，所以含中文的输出命名交给 Python 做。
"""

from __future__ import annotations

import os
import shutil

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
VERSION = "2.0.0"
SRC = os.path.join(BASE, "dist", "_setup", "pdf2img_setup.exe")
DST = os.path.join(BASE, "dist", f"PDF工具箱_安装程序_v{VERSION}.exe")


def main() -> int:
    if not os.path.exists(SRC):
        print(f"missing: {SRC}")
        return 1
    if os.path.exists(DST):
        os.remove(DST)
    shutil.move(SRC, DST)
    size = os.path.getsize(DST)
    print(f"output: {DST}")
    print(f"size  : {size / (1024 * 1024):.1f} MB")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
