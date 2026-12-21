@echo off
rem Standalone IW22 VIQMEL-QMCOD priority runner (no CLI wiring required).
rem Usage from the project root:
rem   scripts\run_iw22_priority.cmd --dry-run
rem   scripts\run_iw22_priority.cmd --limit 3
rem   scripts\run_iw22_priority.cmd
setlocal
set "ROOT=%~dp0.."
set "PYTHONPATH=%ROOT%\src;%PYTHONPATH%"

if exist "%ROOT%\.venv\Scripts\python.exe" (
    set "PY=%ROOT%\.venv\Scripts\python.exe"
) else (
    set "PY=python"
)

"%PY%" "%~dp0run_iw22_priority.py" %*
exit /b %ERRORLEVEL%
