@echo off
REM Double-click this to fetch new jobs into jobs.xlsx.
REM Uses the real Python install rather than the Windows Store alias.

cd /d "%~dp0"

set PY=C:\Users\koppu\AppData\Local\Python\pythoncore-3.14-64\python.exe
if not exist "%PY%" set PY=python

"%PY%" job_tracker.py

echo.
echo ----------------------------------------------------------------
echo Done. Open jobs.xlsx to see today's sheet.
echo ----------------------------------------------------------------
pause
