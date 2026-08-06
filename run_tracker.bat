@echo off
REM Double-click this to fetch new jobs into jobs.xlsx.
REM Close jobs.xlsx in Excel first, or Windows will block the write.

cd /d "%~dp0"

REM Prefer the py launcher; it avoids the Windows Store python.exe alias,
REM which can fail when launched non-interactively.
where py >nul 2>&1 && (set "PY=py") || (set "PY=python")

%PY% job_tracker.py

echo.
echo ----------------------------------------------------------------
echo Done. Open jobs.xlsx to see today's sheet.
echo ----------------------------------------------------------------
pause
