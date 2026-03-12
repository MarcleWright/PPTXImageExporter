@echo off
setlocal

if not exist .venv (
    python -m venv .venv
)

call .venv\Scripts\activate.bat
python -m pip install --upgrade pip
pip install pyinstaller
rmdir /S /Q dist >nul 2>nul
rmdir /S /Q build >nul 2>nul
pyinstaller PPTXMediaExporterCLI.spec --noconfirm

echo.
echo Build complete:
echo   dist\PPTXMediaExporterCLI\
endlocal
