@echo off
setlocal

set "KIND=%~1"
set "PPTX_PATH=%~2"
set "SCRIPT_DIR=%~dp0"
set "PS_SCRIPT=%SCRIPT_DIR%export_with_progress.ps1"

if "%KIND%"=="" exit /b 1
if "%PPTX_PATH%"=="" exit /b 1
if not exist "%PS_SCRIPT%" exit /b 1

powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%PS_SCRIPT%" -PptxPath "%PPTX_PATH%" -Kind "%KIND%"

endlocal
