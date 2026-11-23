@echo off
rem Wellfound auto-apply launcher.
cd /d "%~dp0"
if not exist logs mkdir logs
echo ===== %date% %time% ===== >> logs\wellfound.log
"%~dp0..\..\venv\Scripts\python.exe" wellfound_auto_apply.py >> logs\wellfound.log 2>&1
