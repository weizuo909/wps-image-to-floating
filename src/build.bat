@echo off
chcp 65001 >nul
setlocal
set "PY=python"
cd /d "%~dp0"

echo [0/3] Generate logo...
"%PY%" make_logo.py
if errorlevel 1 goto :err

echo [1/3] PyInstaller package (onefile)...
"%PY%" -m PyInstaller --noconfirm --clean --name "WPS图片转浮动" --windowed --onefile --icon "assets\logo.ico" --add-data "assets;assets" --hidden-import lxml.etree --collect-all lxml main.py
if errorlevel 1 goto :err

echo [2/3] Copy to MiniApps folder...
set "OUT=%~dp0.."
copy /Y "dist\WPS图片转浮动.exe" "%OUT%\WPS图片转浮动.exe" >nul
if exist "assets\logo.png" copy /Y "assets\logo.png" "%OUT%\WPS图片转浮动.png" >nul
if exist "assets\logo.ico" copy /Y "assets\logo.ico" "%OUT%\WPS图片转浮动.ico" >nul
if exist "assets\logo.png" copy /Y "assets\logo.png" "%OUT%\logo.png" >nul
if exist "assets\logo.ico" copy /Y "assets\logo.ico" "%OUT%\logo.ico" >nul

echo.
echo Build OK: %OUT%\WPS图片转浮动.exe
exit /b 0

:err
echo BUILD FAILED
exit /b 1
