@echo off
setlocal

reg delete "HKCU\Software\Classes\SystemFileAssociations\.pptx\shell\ExportPptImages" /f

echo.
echo Context menu removed for .pptx
endlocal
