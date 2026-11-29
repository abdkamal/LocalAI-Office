@echo off
rem Midad setup. Double-click this file.
rem Options are passed on to the installer, for example:  Install.cmd -Silent -Port 3500
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0app\windows\Install.ps1" %*
exit /b %ERRORLEVEL%
