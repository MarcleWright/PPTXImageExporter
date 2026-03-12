@echo off
setlocal

set "SOURCE_DIR=%~dp0"
set "CLI_SOURCE=%SOURCE_DIR%PPTXImageExporterCLI\PPTXImageExporterCLI.exe"
set "PS_SOURCE=%SOURCE_DIR%export_with_progress.ps1"
if not exist "%CLI_SOURCE%" set "CLI_SOURCE=%SOURCE_DIR%PPTXImageExporterCLI.exe"
if not exist "%CLI_SOURCE%" set "CLI_SOURCE=%SOURCE_DIR%dist\PPTXImageExporterCLI\PPTXImageExporterCLI.exe"
if not exist "%CLI_SOURCE%" set "CLI_SOURCE=%SOURCE_DIR%dist\PPTXImageExporterCLI.exe"
if not exist "%PS_SOURCE%" set "PS_SOURCE=%SOURCE_DIR%scripts\export_with_progress.ps1"
set "INSTALL_DIR=%LocalAppData%\PPTXImageExporter"
set "INSTALLED_EXE=%INSTALL_DIR%\PPTXImageExporterCLI.exe"
set "INSTALLED_PS=%INSTALL_DIR%\export_with_progress.ps1"
set "PROG_ID="
set "CLI_SOURCE_DIR="

if not exist "%CLI_SOURCE%" (
    echo Cannot find:
    echo   %CLI_SOURCE%
    echo Please build the CLI package first.
    exit /b 1
)

if not exist "%PS_SOURCE%" (
    echo Cannot find:
    echo   %PS_SOURCE%
    exit /b 1
)

if not exist "%INSTALL_DIR%" mkdir "%INSTALL_DIR%"

for %%I in ("%CLI_SOURCE%") do set "CLI_SOURCE_DIR=%%~dpI"

xcopy "%CLI_SOURCE_DIR%*" "%INSTALL_DIR%\" /E /I /Y >nul
copy /Y "%PS_SOURCE%" "%INSTALLED_PS%" >nul

for /f "usebackq delims=" %%I in (`powershell -NoProfile -ExecutionPolicy Bypass -Command "$v=(Get-Item 'Registry::HKEY_CLASSES_ROOT\.pptx').GetValue(''); if($v){$v}"`) do set "PROG_ID=%%I"

reg add "HKCU\Software\Classes\SystemFileAssociations\.pptx\shell\ExportPptImages" /ve /d "Export PPT Images" /f
reg add "HKCU\Software\Classes\SystemFileAssociations\.pptx\shell\ExportPptImages" /v "Icon" /d "\"%INSTALLED_EXE%\"" /f
reg add "HKCU\Software\Classes\SystemFileAssociations\.pptx\shell\ExportPptImages\command" /ve /d "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"\"%INSTALLED_PS%\"\" \"%%1\"" /f

if defined PROG_ID (
    reg add "HKCU\Software\Classes\%PROG_ID%\shell\ExportPptImages" /ve /d "Export PPT Images" /f
    reg add "HKCU\Software\Classes\%PROG_ID%\shell\ExportPptImages" /v "Icon" /d "\"%INSTALLED_EXE%\"" /f
    reg add "HKCU\Software\Classes\%PROG_ID%\shell\ExportPptImages\command" /ve /d "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"\"%INSTALLED_PS%\"\" \"%%1\"" /f
)

echo.
echo Install completed.
echo CLI source: %CLI_SOURCE%
echo CLI source dir: %CLI_SOURCE_DIR%
echo Script source: %PS_SOURCE%
if defined PROG_ID (
    echo Detected .pptx ProgID: %PROG_ID%
) else (
    echo Warning: .pptx ProgID not detected. Registered only under SystemFileAssociations.
)
echo Right-click a .pptx file and choose "Export PPT Images".
echo On Windows 11, the menu may be under "Show more options".
pause
endlocal
