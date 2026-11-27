@echo off
rem word-live - instalace (spusti PowerShell skript ve stejne slozce)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1" -AddClaudeMd %*
echo.
pause
