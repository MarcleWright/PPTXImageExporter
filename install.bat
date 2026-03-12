@echo off
setlocal

set "SOURCE_DIR=%~dp0"
set "CLI_SOURCE=%SOURCE_DIR%PPTXMediaExporterCLI\PPTXMediaExporterCLI.exe"
set "PS_SOURCE=%SOURCE_DIR%export_with_progress.ps1"
set "RUNNER_SOURCE=%SOURCE_DIR%run_export_kind.bat"
set "UNINSTALL_SOURCE=%SOURCE_DIR%uninstall.bat"
if not exist "%CLI_SOURCE%" set "CLI_SOURCE=%SOURCE_DIR%PPTXMediaExporterCLI.exe"
if not exist "%CLI_SOURCE%" set "CLI_SOURCE=%SOURCE_DIR%dist\PPTXMediaExporterCLI\PPTXMediaExporterCLI.exe"
if not exist "%CLI_SOURCE%" set "CLI_SOURCE=%SOURCE_DIR%dist\PPTXMediaExporterCLI.exe"
if not exist "%PS_SOURCE%" set "PS_SOURCE=%SOURCE_DIR%scripts\export_with_progress.ps1"
if not exist "%RUNNER_SOURCE%" set "RUNNER_SOURCE=%SOURCE_DIR%scripts\run_export_kind.bat"
if not exist "%UNINSTALL_SOURCE%" set "UNINSTALL_SOURCE=%SOURCE_DIR%scripts\uninstall.bat"
set "INSTALL_DIR=%LocalAppData%\PPTXMediaExporter"
set "INSTALLED_EXE=%INSTALL_DIR%\PPTXMediaExporterCLI.exe"
set "INSTALLED_PS=%INSTALL_DIR%\export_with_progress.ps1"
set "INSTALLED_RUNNER=%INSTALL_DIR%\run_export_kind.bat"
set "INSTALLED_UNINSTALL=%INSTALL_DIR%\uninstall.bat"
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

if not exist "%RUNNER_SOURCE%" (
    echo Cannot find:
    echo   %RUNNER_SOURCE%
    exit /b 1
)

if not exist "%UNINSTALL_SOURCE%" (
    echo Cannot find:
    echo   %UNINSTALL_SOURCE%
    exit /b 1
)

if not exist "%INSTALL_DIR%" mkdir "%INSTALL_DIR%"

for %%I in ("%CLI_SOURCE%") do set "CLI_SOURCE_DIR=%%~dpI"

xcopy "%CLI_SOURCE_DIR%*" "%INSTALL_DIR%\" /E /I /Y >nul
copy /Y "%PS_SOURCE%" "%INSTALLED_PS%" >nul
copy /Y "%RUNNER_SOURCE%" "%INSTALLED_RUNNER%" >nul
copy /Y "%UNINSTALL_SOURCE%" "%INSTALLED_UNINSTALL%" >nul

for /f "usebackq delims=" %%I in (`powershell -NoProfile -ExecutionPolicy Bypass -Command "$v=(Get-Item 'Registry::HKEY_CLASSES_ROOT\.pptx').GetValue(''); if($v){$v}"`) do set "PROG_ID=%%I"

call :AddMenu "HKCU\Software\Classes\SystemFileAssociations\.pptx\shell\ExportPptMedia"
if defined PROG_ID call :AddMenu "HKCU\Software\Classes\%PROG_ID%\shell\ExportPptMedia"

echo.
echo Install completed.
echo CLI source: %CLI_SOURCE%
echo CLI source dir: %CLI_SOURCE_DIR%
echo Script source: %PS_SOURCE%
echo Uninstall script: %INSTALLED_UNINSTALL%
if defined PROG_ID (
    echo Detected .pptx ProgID: %PROG_ID%
) else (
    echo Warning: .pptx ProgID not detected. Registered only under SystemFileAssociations.
)
echo Right-click a .pptx file and open "Export PPTX Media".
echo On Windows 11, the menu may be under "Show more options".
echo You can uninstall later by running "%INSTALLED_UNINSTALL%".
pause
endlocal
exit /b 0

:AddMenu
set "BASEKEY=%~1"
reg add "%BASEKEY%" /v "MUIVerb" /d "Export PPTX Media" /f >nul
reg add "%BASEKEY%" /v "Icon" /d "\"%INSTALLED_EXE%\"" /f >nul
reg add "%BASEKEY%" /v "SubCommands" /d "" /f >nul
reg add "%BASEKEY%\shell\001_all" /v "MUIVerb" /d "All" /f >nul
reg add "%BASEKEY%\shell\001_all\command" /ve /d "\"%INSTALLED_RUNNER%\" all \"%%1\"" /f >nul
reg add "%BASEKEY%\shell\002_images" /v "MUIVerb" /d "Images" /f >nul
reg add "%BASEKEY%\shell\002_images\command" /ve /d "\"%INSTALLED_RUNNER%\" image \"%%1\"" /f >nul
reg add "%BASEKEY%\shell\003_videos" /v "MUIVerb" /d "Videos" /f >nul
reg add "%BASEKEY%\shell\003_videos\command" /ve /d "\"%INSTALLED_RUNNER%\" video \"%%1\"" /f >nul
reg add "%BASEKEY%\shell\004_audio" /v "MUIVerb" /d "Audio" /f >nul
reg add "%BASEKEY%\shell\004_audio\command" /ve /d "\"%INSTALLED_RUNNER%\" audio \"%%1\"" /f >nul
exit /b 0
