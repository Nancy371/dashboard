@echo off
setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0"

set "PROJECT_ROOT=%~dp0"
set "PYTHON_EXE=%PROJECT_ROOT%backend\.venv\Scripts\python.exe"

if not exist "%PYTHON_EXE%" (
  echo Project Python not found: %PYTHON_EXE%
  echo If dashboard.pid exists, close the dashboard terminal window manually.
  pause
  exit /b 1
)

echo Stopping dashboard...
"%PYTHON_EXE%" -m backend.app.simple_server --stop
pause
exit /b 0