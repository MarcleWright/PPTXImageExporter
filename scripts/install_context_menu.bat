@echo off
setlocal

set "APP_EXE=%~dp0..\dist\PPTXImageExporter.exe"
for %%I in ("%APP_EXE%") do set "APP_EXE=%%~fI"

if not exist "%APP_EXE%" (
    echo Cannot find:
    echo   %APP_EXE%
    echo Build the GUI exe first, or edit this script to point to your installed path.
    exit /b 1
)

reg add "HKCU\Software\Classes\SystemFileAssociations\.pptx\shell\ExportPptImages" /ve /d "???PPT???" /f
reg add "HKCU\Software\Classes\SystemFileAssociations\.pptx\shell\ExportPptImages" /v "Icon" /d "\"%APP_EXE%\"" /f
reg add "HKCU\Software\Classes\SystemFileAssociations\.pptx\shell\ExportPptImages\command" /ve /d "\"%APP_EXE%\" \"%%1\"" /f

echo.
echo Context menu installed for .pptx
echo If you are on Windows 11, it may appear under "Show more options".
endlocal
