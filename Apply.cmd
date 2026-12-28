@echo off
cd /d "%~dp0"
.venv\Scripts\python.exe apply.py %*
pause
