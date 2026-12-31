@echo off
setlocal EnableExtensions DisableDelayedExpansion
title SheetDock - remove old version, install latest build

rem Removes the installed SheetDock/StatDock add-in and installs the newest build made by GitHub Actions.
rem No Node.js, no .NET SDK, no administrator rights. Excel must be closed.

set "XLL_URL=https://github.com/Ada9digit/Excel_Sheetdock/releases/latest/download/SheetDock64-packed.xll"
set "DESTDIR=%APPDATA%\Microsoft\AddIns"
set "DEST=%DESTDIR%\SheetDock64-packed.xll"
set "TMPXLL=%TEMP%\SheetDock64-packed-%RANDOM%.xll"

echo.
echo [1/4] Checking Excel...
:checkexcel
tasklist /FI "IMAGENAME eq EXCEL.EXE" /NH | find /I "EXCEL.EXE" >nul
if not errorlevel 1 (
    if /I "%~1"=="/wait" (
        echo Waiting for Excel to close. Save your work, then close every Excel window...
        timeout /t 3 /nobreak >nul
        goto checkexcel
    )
    echo Excel is running. Save your work, close every Excel window, then run this again.
    echo This script will not terminate Excel.
    pause
    exit /b 2
)

echo [2/4] Downloading the latest build...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; Invoke-WebRequest -UseBasicParsing -Uri '%XLL_URL%' -OutFile '%TMPXLL%'; Unblock-File -LiteralPath '%TMPXLL%'"
if errorlevel 1 (
    echo Download failed. The build may not be published yet - check the Actions tab, or your connection.
    if exist "%TMPXLL%" del /F /Q "%TMPXLL%"
    pause
    exit /b 5
)

echo [3/4] Removing the old version...
if exist "%DEST%" del /F /Q "%DEST%"
if exist "%DEST%" (
    echo Could not delete %DEST%
    del /F /Q "%TMPXLL%"
    pause
    exit /b 4
)
rem An update keeps the Excel registration, so the add-in stays enabled.
if /I not "%~1"=="/wait" powershell -NoProfile -Command "foreach($v in '16.0','15.0','14.0'){$k='HKCU:\Software\Microsoft\Office\'+$v+'\Excel\Options'; if(Test-Path $k){$p=Get-ItemProperty $k; foreach($n in ($p.PSObject.Properties.Name | Where-Object {$_ -like 'OPEN*'})){ if([string]$p.$n -like '*SheetDock*'){Remove-ItemProperty -Path $k -Name $n; Write-Host ('  removed '+$n+' from Excel '+$v)}}}}"

echo [4/4] Installing the new version...
if not exist "%DESTDIR%" mkdir "%DESTDIR%" >nul 2>&1
move /Y "%TMPXLL%" "%DEST%" >nul
if errorlevel 1 (
    echo Could not install to %DEST%
    pause
    exit /b 6
)

echo.
echo INSTALLATION COMPLETE: %DEST%
echo Open Excel and enable SheetDock in File - Options - Add-ins - Manage Excel Add-ins - Go.
echo.
pause
exit /b 0
