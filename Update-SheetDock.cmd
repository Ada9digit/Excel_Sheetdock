@echo off
setlocal EnableExtensions DisableDelayedExpansion
title SheetDock - remove old version, install latest

rem Removes the installed SheetDock/StatDock add-in and installs the newest build from GitHub (main).
rem Needs: Windows, Node.js 16+ (https://nodejs.org). No administrator rights. Excel must be closed.

set "ZIP_URL=https://codeload.github.com/Ada9digit/Excel_Sheetdock/zip/refs/heads/main"
set "WORK=%TEMP%\SheetDock-Update-%RANDOM%"
set "DEST=%APPDATA%\Microsoft\AddIns\SheetDock64-packed.xll"

echo.
echo [1/5] Checking Excel...
tasklist /FI "IMAGENAME eq EXCEL.EXE" /NH | find /I "EXCEL.EXE" >nul
if not errorlevel 1 (
    echo Excel is running. Save your work, close every Excel window, then run this again.
    echo This script will not terminate Excel.
    pause
    exit /b 2
)

echo [2/5] Checking Node.js...
where node >nul 2>&1
if errorlevel 1 (
    echo Node.js was not found. Install it from https://nodejs.org and run this again.
    pause
    exit /b 3
)

echo [3/5] Removing the old version...
if exist "%DEST%" del /F /Q "%DEST%"
if exist "%DEST%" (
    echo Could not delete %DEST%
    pause
    exit /b 4
)
powershell -NoProfile -Command "foreach($v in '16.0','15.0','14.0'){$k='HKCU:\Software\Microsoft\Office\'+$v+'\Excel\Options'; if(Test-Path $k){$p=Get-ItemProperty $k; foreach($n in ($p.PSObject.Properties.Name | Where-Object {$_ -like 'OPEN*'})){ if([string]$p.$n -like '*SheetDock*'){Remove-ItemProperty -Path $k -Name $n; Write-Host ('  removed '+$n+' from Excel '+$v)}}}}"

echo [4/5] Downloading and building the latest version (first build may download the .NET SDK)...
mkdir "%WORK%" >nul 2>&1
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; Invoke-WebRequest -UseBasicParsing -Uri '%ZIP_URL%' -OutFile '%WORK%\src.zip'; Expand-Archive -LiteralPath '%WORK%\src.zip' -DestinationPath '%WORK%' -Force"
if errorlevel 1 (
    echo Download failed. Check your internet connection.
    pause
    exit /b 5
)
cd /d "%WORK%\Excel_Sheetdock-main" || (echo Source folder not found. & pause & exit /b 6)
call npm run build
if errorlevel 1 (
    echo Build failed. See the messages above.
    pause
    exit /b 7
)

echo [5/5] Installing the new version...
call Installer.bat
set "RESULT=%ERRORLEVEL%"

cd /d "%TEMP%"
rmdir /S /Q "%WORK%" >nul 2>&1
exit /b %RESULT%
