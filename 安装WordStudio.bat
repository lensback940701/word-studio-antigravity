@echo off
chcp 65001 >nul
title Word Studio for Antigravity
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1" %*
set "WORD_STUDIO_EXIT=%ERRORLEVEL%"
echo.
pause
exit /b %WORD_STUDIO_EXIT%
