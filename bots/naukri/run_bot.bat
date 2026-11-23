@echo off
rem Launcher used by Windows Task Scheduler (task "NaukriAutoApply").
cd /d "%~dp0"
if not exist logs mkdir logs
echo ===== %date% %time% ===== >> logs\bot.log
"%~dp0..\..\venv\Scripts\python.exe" naukri_auto_apply.py >> logs\bot.log 2>&1
