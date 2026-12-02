@echo off
rem Installs DATUM Desktop for this Windows user (no admin rights). Double-click to run.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1" %*
echo.
pause
