@echo off
setlocal
cd /d "%~dp0"

set "PY=%~dp0..\.tools\python\python.exe"
if not exist "%PY%" set "PY=python"
set "ICON=%CD%\installer\app.ico"

echo ============================================
echo   Build PDF Toolbox installer
echo ============================================

if not exist "dist\pdf2img_fast\pdf2img_fast.exe" (
  echo [0/5] main app missing, building onedir first...
  "%PY%" -m PyInstaller --noconfirm --clean --onedir --windowed --name pdf2img_fast --icon "%ICON%" --collect-data docx --collect-submodules docx --hidden-import selftest --hidden-import windnd pdf2img_gui.py
  if errorlevel 1 goto err
) else (
  echo [0/5] main app found, skip
)

echo [1/5] icon...
"%PY%" installer\make_icon.py
if errorlevel 1 goto err

echo [2/5] uninstaller...
if exist "dist\uninstall.exe" del /f /q "dist\uninstall.exe"
"%PY%" -m PyInstaller --noconfirm --clean --onefile --windowed --name uninstall --icon "%ICON%" --distpath "dist" --workpath "build\uninstall" --specpath "build\uninstall" installer\uninstaller.py
if errorlevel 1 goto err

echo [3/5] staging payload...
if exist "installer\_stage" rmdir /s /q "installer\_stage"
mkdir "installer\_stage\payload"
xcopy "dist\pdf2img_fast" "installer\_stage\payload" /e /i /q /y >nul
if errorlevel 1 goto err
copy /y "dist\uninstall.exe" "installer\_stage\payload\uninstall.exe" >nul
copy /y "%ICON%" "installer\_stage\payload\app.ico" >nul

echo [4/5] installer, payload ~120MB, please wait...
"%PY%" -m PyInstaller --noconfirm --clean --onefile --windowed --name pdf2img_setup --icon "%ICON%" --splash "%CD%\installer\splash.png" --add-data "%CD%\installer\_stage\payload;payload" --add-data "%CD%\installer\app_icon.png;." --distpath "dist\_setup" --workpath "build\installer" --specpath "build\installer" "%CD%\installer\installer.py"
if errorlevel 1 goto err

echo [5/5] finalize...
"%PY%" installer\finalize.py
if errorlevel 1 goto err
rmdir /s /q "installer\_stage" 2>nul
rmdir /s /q "dist\_setup" 2>nul

echo.
echo DONE. See dist folder.
exit /b 0

:err
echo.
echo [FAILED] installer not generated.
exit /b 1
