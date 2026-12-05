@echo off
rem Interactive one-click IW29 export (Desktop shortcut / double-click).
rem Shows a success/failure summary and waits so the window is readable.
rem Task Scheduler should use scripts\run_export.cmd instead (no pause).
title IW29 export
cd /d "%~dp0"

echo Exporting SAP IW29 to the synced SharePoint folder...
echo Leave SAP alone while this runs.
echo.

call "%~dp0scripts\run_export.cmd" run
set "CODE=%ERRORLEVEL%"

echo.
if "%CODE%"=="0" (
    echo Done. The workbook is in the OneDrive folder and will sync to SharePoint.
) else if "%CODE%"=="8" (
    echo The report ran, but nothing matched the selection. Nothing was saved.
) else (
    echo FAILED with exit code %CODE%.
    echo Details: "%CD%\logs\iw29_export.log"
)

echo.
pause
exit /b %CODE%
