@echo off
setlocal
set "SCRIPT_DIR=%~dp0"

echo ========================================
echo   TBS Attendance Updater
echo ========================================

if "%~1"=="" (
    echo.
    echo Drag a Zoom CSV file onto this script, OR
    set /p "CSV_FILE=Enter the full path to your CSV file: "
) else (
    set "CSV_FILE=%~1"
)

echo.
echo Processing: %CSV_FILE%
echo.

cd /d "%SCRIPT_DIR%"

where python >nul 2>&1
if %errorlevel%==0 (
    python "%SCRIPT_DIR%update_attendance.py" "%CSV_FILE%"
) else (
    py "%SCRIPT_DIR%update_attendance.py" "%CSV_FILE%"
)

echo.
pause
