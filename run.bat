@echo off
cd /d "%~dp0"
if exist "dist\biblio-stat.exe" (
  start "" "dist\biblio-stat.exe"
) else (
  python main.py
  if errorlevel 1 pause
)
