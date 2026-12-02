@echo off
rem Removes DATUM Desktop for this Windows user. Double-click to run.
copy /y "%~dp0uninstall.ps1" "%TEMP%\datum-uninstall.ps1" >nul
rem "(goto)" leaves this batch file first, so it can be deleted with its folder.
(goto) 2>nul & powershell -NoProfile -ExecutionPolicy Bypass -File "%TEMP%\datum-uninstall.ps1" & pause
