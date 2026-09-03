@echo off
rem ==========================================================================
rem start_mysql.bat - start/stop local MySQL. PowerShell-FREE (closed net safe).
rem Pure ASCII only (Korean in .bat breaks cp949 cmd).
rem mysqld runs in its OWN window so it survives this control window closing.
rem ==========================================================================
setlocal
title MySQL control

rem --- locate mysqld --------------------------------------------------------
rem 2026-09-01 server PC replaced: base is C:\server now, was D:\OneDrive.
rem Order matters - first hit wins. To use another folder without editing this
rem file:   set WEBMON_MYSQL_BIN=C:\somewhere\mysql\bin
set "MYSQL_BIN="
if defined WEBMON_MYSQL_BIN if exist "%WEBMON_MYSQL_BIN%\mysqld.exe" set "MYSQL_BIN=%WEBMON_MYSQL_BIN%"
if not defined MYSQL_BIN if exist "C:\server\mysql\bin\mysqld.exe"    set "MYSQL_BIN=C:\server\mysql\bin"
if not defined MYSQL_BIN if exist "%~dp0mysql\bin\mysqld.exe"          set "MYSQL_BIN=%~dp0mysql\bin"
if not defined MYSQL_BIN if exist "D:\mysql\bin\mysqld.exe"            set "MYSQL_BIN=D:\mysql\bin"
if not defined MYSQL_BIN if exist "D:\OneDrive\mysql\bin\mysqld.exe"   set "MYSQL_BIN=D:\OneDrive\mysql\bin"
if not defined MYSQL_BIN if exist "%~dp0..\..\mysql\bin\mysqld.exe"   set "MYSQL_BIN=%~dp0..\..\mysql\bin"
if not defined MYSQL_BIN (
    echo [ERROR] mysqld.exe not found.
    echo         Looked in C:\server\mysql\bin, this folder\mysql\bin,
    echo         D:\mysql\bin, D:\OneDrive\mysql\bin
    echo         Set WEBMON_MYSQL_BIN to your mysql\bin folder, then run again.
    pause
    exit /b 1
)
set "MYSQLD=%MYSQL_BIN%\mysqld.exe"
set "MYSQLADMIN=%MYSQL_BIN%\mysqladmin.exe"
set "DATADIR=%MYSQL_BIN%\..\data"

rem --- OneDrive conflict-copy guard (if exist wildcard, no PowerShell) -------
set "CONFLICT="
if exist "%DATADIR%\ibdata1-*"  set "CONFLICT=1"
if exist "%DATADIR%\undo_001-*" set "CONFLICT=1"
if exist "%DATADIR%\undo_002-*" set "CONFLICT=1"
if defined CONFLICT (
    echo [ERROR] OneDrive conflict copy found = DB sync not finished or broken.
    echo         Wait for OneDrive sync to finish, then run again. Else restore backup.
    pause
    exit /b 1
)

rem --- already running? (netstat, no PowerShell) ----------------------------
"%MYSQLADMIN%" -h 127.0.0.1 --port=3306 -u root ping >nul 2>&1
if %errorlevel%==0 (
    echo [DB] MySQL already running on 127.0.0.1:3306
    goto :running
)

echo [DB] Starting MySQL...
rem own window (NOT /B) so mysqld survives this control window; --console shows
rem any startup error in that window for diagnosis.
start "MySQL server - DO NOT CLOSE" /MIN "%MYSQLD%" --console

set /a cnt=0
:wait_loop
ping -n 2 127.0.0.1 >nul
"%MYSQLADMIN%" -h 127.0.0.1 --port=3306 -u root ping >nul 2>&1
if %errorlevel%==0 goto :started
set /a cnt+=1
if %cnt% lss 15 goto :wait_loop
echo [ERROR] MySQL start timeout (15s). Check the "MySQL server" window for errors.
pause
exit /b 1

:started
echo [DB] MySQL started OK

:running
echo.
echo  +-----------------------------------------+
echo  ^|  MySQL running  (127.0.0.1:3306)        ^|
echo  ^|                                         ^|
echo  ^|  Q : Stop MySQL and close               ^|
echo  +-----------------------------------------+
echo.
choice /C Q /N /M "Input: "

echo.
echo [DB] Stopping MySQL...
"%MYSQLADMIN%" -h 127.0.0.1 --port=3306 -u root shutdown >nul 2>&1

set /a cnt=0
:stop_loop
ping -n 2 127.0.0.1 >nul
"%MYSQLADMIN%" -h 127.0.0.1 --port=3306 -u root ping >nul 2>&1
if %errorlevel% neq 0 (
    echo [DB] MySQL stopped
    goto :done
)
set /a cnt+=1
if %cnt% lss 10 goto :stop_loop

echo [WARN] Clean shutdown failed -- force kill
taskkill /F /IM mysqld.exe >nul 2>&1
echo [DB] MySQL force killed

:done
ping -n 2 127.0.0.1 >nul
endlocal
