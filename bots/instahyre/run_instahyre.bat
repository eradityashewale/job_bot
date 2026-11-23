@echo off
rem Instahyre auto-apply launcher.
cd /d "%~dp0"
if not exist logs mkdir logs
echo ===== %date% %time% ===== >> logs\instahyre.log
"%~dp0..\..\venv\Scripts\python.exe" instahyre_auto_apply.py >> logs\instahyre.log 2>&1
