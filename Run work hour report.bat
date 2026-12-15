@echo off
rem One-click monthly working-hours report (Windows)
cd /d "%~dp0"
set /p MONTH=Which month? (e.g. 2026-03): 
python tools\run_month.py %MONTH% %*
echo.
echo Open the Run check file first, then the report.
pause
