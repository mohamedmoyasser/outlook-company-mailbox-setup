@echo off
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Setup-OutlookCompanyMailbox-GUI.ps1"
if errorlevel 1 pause
