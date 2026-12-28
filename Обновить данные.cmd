@echo off
chcp 65001 >nul
title FORBO Orders - Refresh Data
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0refresh-data.ps1" %*
echo.
pause
