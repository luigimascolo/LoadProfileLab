@echo off
setlocal
cd /d "%~dp0"

set "VENV_DIR=C:\PythonEnvs\AnalisiConsumi"

if not exist "C:\PythonEnvs" mkdir "C:\PythonEnvs"

if not exist "%VENV_DIR%\Scripts\python.exe" (
  py -3 -m venv "%VENV_DIR%"
  if errorlevel 1 (
    echo Impossibile creare l'ambiente virtuale in %VENV_DIR%.
    echo Verifica che Python 3 sia installato e che C:\PythonEnvs sia accessibile.
    exit /b 1
  )
)

call "%VENV_DIR%\Scripts\activate.bat"
python -m pip install --upgrade pip
python -m pip install -r "%~dp0requirements.txt"

echo.
echo Ambiente virtuale pronto in: %VENV_DIR%
echo Per attivarlo manualmente:
echo   %VENV_DIR%\Scripts\activate
pause
