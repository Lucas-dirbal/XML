@echo off
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0service\install_monitor_task.ps1" -StartNow
