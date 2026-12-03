@echo off
chcp 65001 >nul
cd /d "%~dp0"
py -3.11 -m pip install --no-input --disable-pip-version-check -i https://pypi.tuna.tsinghua.edu.cn/simple pyinstaller

rem Fast folder build (recommended: no per-launch extraction)
py -3.11 -m PyInstaller --noconfirm --clean --onedir --windowed --name pdf2img_fast --paths "%~dp0vendor_runtime" --add-data "%~dp0vendor_runtime\fitz;fitz" --add-data "%~dp0vendor_runtime\pymupdf;pymupdf" --exclude-module PIL --hidden-import selftest --hidden-import windnd pdf2img_gui.py

rem Portable single-file backup (slower startup)
py -3.11 -m PyInstaller --noconfirm --clean --onefile --windowed --name pdf2img --paths "%~dp0vendor_runtime" --add-data "%~dp0vendor_runtime\fitz;fitz" --add-data "%~dp0vendor_runtime\pymupdf;pymupdf" --exclude-module PIL --hidden-import selftest --hidden-import windnd pdf2img_gui.py

echo Build done:
echo   dist\pdf2img_fast\pdf2img_fast.exe  (recommended)
echo   dist\pdf2img.exe                    (single-file backup)
pause
