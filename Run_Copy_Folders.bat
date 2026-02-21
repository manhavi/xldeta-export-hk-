@echo off
cd /d "%~dp0"
title HK HUB - Folder Copy
echo HK HUB - Copying OV and Round Shape folders...
echo.
echo Running from folder: %~dp0
echo (Is folder me OV.xlsx, Round Shap.xlsx, CopyFoldersFromExcel.ps1 hona chahiye.)
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0CopyFoldersFromExcel.ps1"
if errorlevel 1 (
    echo.
    echo Script error aaya. Upar wala message padhe. README me "Code run nahi ho raha?" section bhi dekhe.
)
echo.
pause
