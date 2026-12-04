@echo off
setlocal
cd /d "%~dp0"
if "%~1"=="" (
  echo Uso: run_month.bat data\raw\ExportData_ottobre.csv
  exit /b 1
)

set "VENV_DIR=C:\PythonEnvs\AnalisiConsumi"
if not exist "%VENV_DIR%\Scripts\activate.bat" (
  echo Ambiente virtuale non trovato: %VENV_DIR%
  echo Esegui prima setup_venv.bat
  exit /b 1
)

call "%VENV_DIR%\Scripts\activate.bat"
python "%~dp0genera_report.py" "%~1"
pause
