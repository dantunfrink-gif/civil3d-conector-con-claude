@echo off
cd /d "%~dp0"
py -3.12 -V >nul 2>&1
if errorlevel 1 (
  echo Falta Python 3.12. Abra PowerShell y ejecute:
  echo winget install -e --id Python.Python.3.12 --scope user
  echo Luego vuelva a abrir INSTALAR.bat
  pause
  exit /b 1
)
py -3.12 -X utf8 instalar.py
pause
