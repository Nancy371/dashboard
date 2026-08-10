@echo off
setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0"

set "PROJECT_ROOT=%~dp0"
set "PYTHON_EXE=%PROJECT_ROOT%backend\.venv\Scripts\python.exe"

if not exist "%PYTHON_EXE%" (
  echo Project Python not found: %PYTHON_EXE%
  echo Please run: backend\.venv\Scripts\python.exe -m pip install -r backend\requirements.txt
  pause
  exit /b 1
)

"%PYTHON_EXE%" --version >nul 2>&1
if errorlevel 1 (
  echo Project Python is not functional: %PYTHON_EXE%
  pause
  exit /b 1
)

echo Starting dashboard...
echo Python: %PYTHON_EXE%
"%PYTHON_EXE%" -m backend.app.simple_server --daemon
if errorlevel 1 (
  echo Dashboard failed to start. Check logs\dashboard.log and logs\dashboard.err.
  pause
  exit /b 1
)
echo Dashboard is ready: http://localhost:8000/
exit /b 0
