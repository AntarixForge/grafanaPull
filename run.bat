@echo off
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Python environment not found. Follow README.md installation steps first.
  pause
  exit /b 1
)
".venv\Scripts\python.exe" app.py
pause
