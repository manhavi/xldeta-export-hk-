@echo off
cd /d "%~dp0"
title HK HUB - Folder Copy
echo HK HUB - Copying OV and Round Shape folders...
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0CopyFoldersFromExcel.ps1"
echo.
pause
