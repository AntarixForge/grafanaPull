@echo off
cd /d "%~dp0"
".venv\Scripts\python.exe" app.py --scheduled >> logs\scheduled.log 2>&1
