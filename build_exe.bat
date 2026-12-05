@echo off
chcp 65001 >nul
cd /d "%~dp0"

rem 打包所需的运行时依赖：PyMuPDF / python-docx / Pillow（Pillow 用于旋转、透明度、去背）
py -3.11 -m pip install --no-input --disable-pip-version-check -i https://pypi.tuna.tsinghua.edu.cn/simple pyinstaller python-docx pillow

set VENDOR_ARGS=
if exist "%~dp0vendor_runtime\fitz" set VENDOR_ARGS=--paths "%~dp0vendor_runtime" --add-data "%~dp0vendor_runtime\fitz;fitz" --add-data "%~dp0vendor_runtime\pymupdf;pymupdf"

rem python-docx 自带模板 default.docx，必须一起打包，否则 Document() 会报找不到模板
set DOCX_ARGS=--collect-data docx --collect-submodules docx

rem Fast folder build (recommended: no per-launch extraction)
py -3.11 installer\make_icon.py
set ICON=--icon "%~dp0installer\app.ico"
py -3.11 -m PyInstaller --noconfirm --clean --onedir --windowed --name pdf2img_fast %ICON% %VENDOR_ARGS% %DOCX_ARGS% --hidden-import selftest --hidden-import windnd pdf2img_gui.py

rem Portable single-file backup (slower startup)
py -3.11 -m PyInstaller --noconfirm --clean --onefile --windowed --name pdf2img %ICON% %VENDOR_ARGS% %DOCX_ARGS% --hidden-import selftest --hidden-import windnd pdf2img_gui.py

echo Build done:
echo   dist\pdf2img_fast\pdf2img_fast.exe  (recommended)
echo   dist\pdf2img.exe                    (single-file backup)
pause
