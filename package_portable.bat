@echo off
setlocal

set "ROOT_DIR=%~dp0"
set "CLI_DIR=%ROOT_DIR%dist\PPTXMediaExporterCLI"
set "CLI_EXE=%CLI_DIR%\PPTXMediaExporterCLI.exe"
set "PACKAGE_DIR=%ROOT_DIR%release\PPTXMediaExporterPortable"
set "ZIP_PATH=%ROOT_DIR%release\PPTXMediaExporterPortable.zip"

if not exist "%CLI_EXE%" (
    echo Cannot find:
    echo   %CLI_EXE%
    echo Run build.bat first.
    exit /b 1
)

if exist "%PACKAGE_DIR%" rmdir /S /Q "%PACKAGE_DIR%"
if not exist "%ROOT_DIR%release" mkdir "%ROOT_DIR%release"

mkdir "%PACKAGE_DIR%"
xcopy "%CLI_DIR%" "%PACKAGE_DIR%\PPTXMediaExporterCLI\" /E /I /Y >nul
copy /Y "%ROOT_DIR%\scripts\export_with_progress.ps1" "%PACKAGE_DIR%\export_with_progress.ps1" >nul
copy /Y "%ROOT_DIR%\scripts\run_export_kind.bat" "%PACKAGE_DIR%\run_export_kind.bat" >nul
copy /Y "%ROOT_DIR%\install.bat" "%PACKAGE_DIR%\install.bat" >nul
copy /Y "%ROOT_DIR%\uninstall.bat" "%PACKAGE_DIR%\uninstall.bat" >nul

powershell -NoProfile -ExecutionPolicy Bypass -Command "if (Test-Path '%ZIP_PATH%') { Remove-Item '%ZIP_PATH%' -Force }; Compress-Archive -Path '%PACKAGE_DIR%\*' -DestinationPath '%ZIP_PATH%'"

echo.
echo Portable package created:
echo   %ZIP_PATH%
endlocal
