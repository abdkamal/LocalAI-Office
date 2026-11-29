@echo off
rem Removes Midad. The same uninstaller is in Windows Settings > Apps and in the Start menu.
set "MIDAD=%LOCALAPPDATA%\Midad\app\windows\Uninstall.ps1"
if not exist "%MIDAD%" set "MIDAD=%~dp0app\windows\Uninstall.ps1"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%MIDAD%" %*
exit /b %ERRORLEVEL%
