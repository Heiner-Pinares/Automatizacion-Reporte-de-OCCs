@echo off
setlocal EnableExtensions

for %%I in ("%~dp0.") do set "SCRIPT_DIR=%%~fI"
set "PYTHON_EXE=python"

if exist "%SCRIPT_DIR%\.venv\Scripts\python.exe" set "PYTHON_EXE=%SCRIPT_DIR%\.venv\Scripts\python.exe"
if exist "%SCRIPT_DIR%\venv\Scripts\python.exe" set "PYTHON_EXE=%SCRIPT_DIR%\venv\Scripts\python.exe"

cd /d "%SCRIPT_DIR%"
if not exist "%SCRIPT_DIR%\logs" mkdir "%SCRIPT_DIR%\logs"

set "PYTHONIOENCODING=utf-8"
set "PYTHONUTF8=1"
set "PYTHONUNBUFFERED=1"

echo [%date% %time%] INICIO Reporte OCCs - usuario %USERNAME% >> "%SCRIPT_DIR%\logs\launcher_nintex.log"
"%PYTHON_EXE%" -u "%SCRIPT_DIR%\automatizar_nintex.py" %* >> "%SCRIPT_DIR%\logs\launcher_nintex.log" 2>&1
set "RC=%ERRORLEVEL%"
echo [%date% %time%] FIN Reporte OCCs - codigo %RC% >> "%SCRIPT_DIR%\logs\launcher_nintex.log"

exit /b %RC%

