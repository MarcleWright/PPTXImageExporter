@echo off
setlocal

set "INSTALL_DIR=%LocalAppData%\PPTXImageExporter"
set "PROG_ID="

for /f "usebackq delims=" %%I in (`powershell -NoProfile -ExecutionPolicy Bypass -Command "$v=(Get-Item 'Registry::HKEY_CLASSES_ROOT\.pptx').GetValue(''); if($v){$v}"`) do set "PROG_ID=%%I"

reg delete "HKCU\Software\Classes\SystemFileAssociations\.pptx\shell\ExportPptImages" /f >nul 2>nul
if defined PROG_ID reg delete "HKCU\Software\Classes\%PROG_ID%\shell\ExportPptImages" /f >nul 2>nul

if exist "%INSTALL_DIR%" rmdir /S /Q "%INSTALL_DIR%" >nul 2>nul

echo.
echo Uninstall completed.
pause
endlocal
