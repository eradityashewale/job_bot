@echo off
rem Live run. For a safe preview use: run_teacher_outreach.bat --dry-run
cd /d "%~dp0"
if not exist logs mkdir logs
echo ===== %date% %time% ===== >> logs\teacher_outreach.log
"%~dp0..\..\venv\Scripts\python.exe" teacher_outreach.py %* >> logs\teacher_outreach.log 2>&1
