@echo off
setlocal
set "SCRIPT_DIR=%~dp0"

echo ========================================
echo   TBS Attendance Manager
echo   Starting server...
echo ========================================

REM Kill any previous instance of attendance_web.py
powershell -NoProfile -Command "Get-CimInstance Win32_Process -Filter \"CommandLine LIKE '%%attendance_web.py%%'\" | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }" >nul 2>&1
timeout /t 1 /nobreak >nul

REM Open browser after a short delay so the server has time to bind the port
start "" /min cmd /c "timeout /t 2 /nobreak >nul & start "" http://localhost:5050"

cd /d "%SCRIPT_DIR%"

where python >nul 2>&1
if %errorlevel%==0 (
    python "%SCRIPT_DIR%attendance_web.py"
) else (
    py "%SCRIPT_DIR%attendance_web.py"
)

pause
