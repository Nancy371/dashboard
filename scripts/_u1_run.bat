@echo off
cd /d "%~dp0.."
python scripts/_u1_diag2.py
echo EXIT_CODE=%ERRORLEVEL%
