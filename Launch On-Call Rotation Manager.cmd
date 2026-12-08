@echo off
start "" powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0OnCallRotationManager.ps1"
exit /b
