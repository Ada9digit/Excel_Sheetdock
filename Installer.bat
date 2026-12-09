@echo off
setlocal EnableExtensions DisableDelayedExpansion
title Install SheetDock - Per-user

echo.
echo ============================================================
echo        SHEETDOCK / STATDOCK - INSTALLER
echo ============================================================
echo.

set "SRC=%~dp0SheetDock64-packed.xll"
set "DESTDIR=%APPDATA%\Microsoft\AddIns"
set "DEST=%DESTDIR%\SheetDock64-packed.xll"

if not exist "%SRC%" (
    echo ERROR: XLL file not found:
    echo   %SRC%
    echo.
    echo Place this BAT in the same folder as SheetDock64-packed.xll.
    echo.
    pause
    exit /b 1
)

echo [1/3] Checking Excel...
tasklist /FI "IMAGENAME eq EXCEL.EXE" /NH | find /I "EXCEL.EXE" >nul
if not errorlevel 1 (
    echo.
    echo Excel is running. Save your work and close every Excel window,
    echo then run this installer again.
    echo The installer will not terminate Excel automatically.
    echo.
    pause
    exit /b 2
)

echo.
echo [2/3] Unblocking downloaded XLL...
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "Unblock-File -LiteralPath '%SRC%' -ErrorAction Stop"
if errorlevel 1 (
    echo.
    echo ERROR: Failed to unblock the XLL:
    echo   %SRC%
    echo.
    pause
    exit /b 3
)

echo.
echo [3/3] Installing for the current Windows user...
if not exist "%DESTDIR%" mkdir "%DESTDIR%" >nul 2>&1
if not exist "%DESTDIR%" (
    echo ERROR: Could not create destination:
    echo   %DESTDIR%
    pause
    exit /b 4
)

copy /Y "%SRC%" "%DEST%" >nul
if errorlevel 1 (
    echo.
    echo ERROR: Failed to copy the XLL to:
    echo   %DEST%
    echo.
    pause
    exit /b 5
)

powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "Unblock-File -LiteralPath '%DEST%' -ErrorAction Stop"
if errorlevel 1 (
    echo WARNING: The installed XLL could not be unblocked automatically.
    echo If Excel blocks it, use Properties -^> Unblock on:
    echo   %DEST%
)

echo.
echo ============================================================
echo INSTALLATION COMPLETE
echo ============================================================
echo.
echo Installed:
echo   %DEST%
echo.
echo Open Excel and enable SheetDock in:
echo File -^> Options -^> Add-ins -^> Manage Excel Add-ins -^> Go
echo.
echo No administrator privileges were required.
echo.
pause
exit /b 0
