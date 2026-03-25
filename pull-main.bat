@echo off
setlocal
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0pull-main.ps1"
endlocal
