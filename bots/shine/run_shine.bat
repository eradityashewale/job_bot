@echo off
rem Shine.com auto-apply launcher.
cd /d "%~dp0"
if not exist logs mkdir logs
echo ===== %date% %time% ===== >> logs\shine.log
"%~dp0..\..\venv\Scripts\python.exe" shine_auto_apply.py >> logs\shine.log 2>&1
