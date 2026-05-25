@echo off
setlocal
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0convert_tp1200_audit_to_txt.ps1" %*
pause
