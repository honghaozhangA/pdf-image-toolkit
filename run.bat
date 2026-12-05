@echo off
chcp 65001 >nul
cd /d "%~dp0"

rem 优先用项目自带的便携版 Python（D:\zhh-project\.tools\python），没有则回退到系统 py -3.11
set "LOCAL_PY=%~dp0..\.tools\python\python.exe"
if exist "%LOCAL_PY%" (
    "%LOCAL_PY%" pdf2img_gui.py
) else (
    py -3.11 pdf2img_gui.py
)
if errorlevel 1 pause
