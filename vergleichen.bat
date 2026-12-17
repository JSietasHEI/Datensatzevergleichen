@echo off
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Virtuelle Umgebung fehlt - bitte zuerst einrichten, siehe README.md
  pause
  exit /b 2
)
".venv\Scripts\python.exe" vergleich.py %*
pause
