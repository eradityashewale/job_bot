@echo off
rem Sends emails. For a safe preview use: run_linkedin.bat --dry-run
cd /d "%~dp0"
if not exist logs mkdir logs
echo ===== %date% %time% ===== >> logs\linkedin.log
"%~dp0..\..\venv\Scripts\python.exe" linkedin_email_apply.py %* >> logs\linkedin.log 2>&1
