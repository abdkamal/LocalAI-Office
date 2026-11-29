@echo off
rem Double-click this file to install. It runs install.ps1 regardless of the PowerShell execution policy.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1"
