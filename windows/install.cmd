@echo off
rem Office-Live - instalace (spusti PowerShell skript ve stejne slozce)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1" -AddClaudeMd %*
echo.
pause
