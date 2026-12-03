# PDF 转图片工具

本地桌面工具。每页导出一张图片，默认保留公章，可选去掉文字水印。

## 从 Git 仓库克隆后怎么跑

仓库只存源码，`dist/`、`vendor/`、`vendor_runtime/` 都不入库（体积大，且可重建）。

```bat
py -3.11 -m pip install -r requirements.txt
py -3.11 selftest.py
run.bat
```

`run.bat` 从源码启动界面；要生成可分发 EXE，双击 `build_exe.bat`，再运行 `python package.py` 打 zip。`py -3.11` 是因为系统 Python 3.11 自带 tkinter；用别的 Python 需确认它带 tkinter。

## 运行哪个

**推荐双击 `dist\pdf2img_fast\pdf2img_fast.exe`**（文件夹版，启动最快）。

`dist\pdf2img.exe` 是单文件便携版，启动时要先把 42MB 内容解压到临时目录，实测约 13 秒；文件夹版实测约 0.5–1 秒。两者功能一样。

## 发给朋友

直接发 `dist\pdf2img_fast_v1.zip`（约 42MB）。里面已包含：

- `pdf2img_fast\pdf2img_fast.exe`
- `pdf2img_fast\_internal\`（全部运行依赖）
- `README.txt`（使用说明）

朋友解压后进入 `pdf2img_fast` 文件夹双击 EXE 即可，无需装 Python。注意是 Windows 64 位版本。

重新生成 zip：`python package.py`。

## 为什么选桌面版

- **网页要部署服务器**：浏览器沙箱不能批量读写本地 PDF/图片，要么上传到服务器，要么本机起一个服务进程；静态网页只能靠 WASM 勉强做，批量导出和去水印都别扭。
- **CLI 最快但不好用**：适合脚本批处理，不适合日常手动挑文件、调 DPI。
- **桌面版最省事**：本地直接渲染，不上传文件、不部署、不联网；选文件 → 设 DPI → 点开始。

## 使用

1. 双击 `dist\pdf2img_fast\pdf2img_fast.exe`。
2. 添加 PDF（可多选），或者直接把 PDF 文件拖进窗口，松开即可加入列表；重复文件会自动跳过。
3. 输出目录默认是**桌面**；勾选「输出到源 PDF 所在目录」后，每个 PDF 会输出到它自己所在的文件夹（多选跨目录时更方便）。
4. 设置 DPI（默认 300）、格式（PNG / JPG）。JPG 还能调质量。
5. 需要去水印时勾选并填关键词，多个用 `|` 分隔，支持正则，例如：`内部资料|WATERMARK|第\d+页`。
6. 点「开始转换」。

输出文件名格式：`<PDF文件名>_p001.png`、`_p002.png` ...

## DPI 是什么

DPI = 每英寸像素数，简单理解就是**清晰度**：

| DPI | 适用场景 |
|---|---|
| 150 | 屏幕看、微信发，文件小 |
| 300 | 打印、存档，默认推荐 |
| 600 | 要放大看细节，文件很大 |

A4 纸 300 DPI ≈ 2480×3508 像素。

## 公章与去水印

- 公章：PDF 里的电子签章、批注、矢量图、图片会随页面一起渲染，默认保留。`annots=True`。
- 去水印：只对**文字层**生效。匹配到的文字会被删除，图片和矢量图形不动，所以不会误删公章。
- 能力边界：如果水印已经和正文烙在同一张位图里，任何通用工具都无法可靠区分水印和正文/公章，强行处理会连章一起破坏。这种情况建议保留原图，不提供伪功能。

## 启动速度优化做了什么

- 默认交付**文件夹版**，免去每次启动解压 42MB。
- 去掉 Pillow，改用 PyMuPDF 直接保存 JPG，少一个 11MB 依赖。
- 打包时排除 `mupdf-devel` 开发文件（约 6MB）。

## 目录

| 文件 | 作用 |
|---|---|
| `dist\pdf2img_fast\` | 推荐运行的文件夹版 |
| `dist\pdf2img.exe` | 单文件便携备份，启动慢 |
| `run.bat` | 用系统 Python 启动源码版 |
| `build_exe.bat` | 重新打包两个版本 |
| `pdf2img_core.py` | 转换与去水印逻辑 |
| `pdf2img_gui.py` | 桌面界面 |
| `selftest.py` | 最小自测 |
| `vendor\` | 开发用完整 PyMuPDF |
| `vendor_runtime\` | 打包用精简 PyMuPDF |

## 自检

```bat
dist\pdf2img_fast\pdf2img_fast.exe --selftest
```

会在同目录写入 `selftest_result.txt`，内容为 `SELFTEST OK`。

## 重新打包

双击 `build_exe.bat`。
