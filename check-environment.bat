@echo off
setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0"

set "PROJECT_ROOT=%~dp0"
set "PYTHON_EXE=%PROJECT_ROOT%backend\.venv\Scripts\python.exe"

if not exist "%PYTHON_EXE%" (
  echo Project Python not found: %PYTHON_EXE%
  pause
  exit /b 1
)

echo Python: %PYTHON_EXE%
"%PYTHON_EXE%" -m backend.app.simple_server --check
pause
exit /b 0