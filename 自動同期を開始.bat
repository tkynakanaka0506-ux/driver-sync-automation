@echo off
powershell -NoProfile -ExecutionPolicy RemoteSigned -File "%~dp0setup_local_sync.ps1"
pause
