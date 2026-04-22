@echo off
title Fourzero Digital - Command Centre
color 0C
setlocal enabledelayedexpansion
cd /d "%~dp0"

echo.
echo  =================================================
echo    FOURZERO DIGITAL - Agency Command Centre
echo  =================================================
echo.

REM Auto-migrate data from previous install if this folder has no DB yet
if not exist "fourzero.db" (
    set "FOUND="
    for %%D in ("%USERPROFILE%\Desktop" "%USERPROFILE%\Documents" "%USERPROFILE%\Downloads") do (
        for /f "delims=" %%F in ('dir /b /s "%%~D\fourzero.db" 2^>nul') do (
            if not defined FOUND (
                set "FOUND=%%F"
            )
        )
    )
    if defined FOUND (
        echo  Found existing database from previous install:
        echo    !FOUND!
        echo.
        choice /c YN /m "  Copy this data into the new install"
        if !errorlevel!==1 (
            copy /Y "!FOUND!" "fourzero.db" >nul
            echo   Data copied.
            echo.
        )
    )
)

echo  Checking Python...
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo  ERROR: Python not found. Install from https://www.python.org/downloads/
    echo  IMPORTANT: Tick "Add Python to PATH" during install.
    pause & exit /b 1
)

echo  Installing / checking packages...
pip install flask openpyxl python-docx pillow --quiet 2>nul

REM Daily backup of DB
if exist "fourzero.db" (
    if not exist "db_backups" mkdir db_backups
    set "DAY=%DATE:~-4%-%DATE:~3,2%-%DATE:~0,2%"
    if not exist "db_backups\fourzero_!DAY!.db" (
        copy /Y "fourzero.db" "db_backups\fourzero_!DAY!.db" >nul
        echo   Daily backup saved.
    )
)

echo.
echo  -------------------------------------------------
echo    Server starting at http://localhost:5000
echo    From other devices: http://YOUR-IP:5000 (run ipconfig)
echo    Press Ctrl+C to stop.
echo  -------------------------------------------------
echo.
python server.py
pause
