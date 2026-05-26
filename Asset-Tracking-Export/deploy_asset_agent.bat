@echo off
setlocal EnableDelayedExpansion

:: ============================================================
::  Asset Agent Installer
::  Deploys the asset registration tool and enforces local config.
:: ============================================================

:: --- Elevation check ---
net session >nul 2>&1
if %errorLevel% neq 0 (
    echo Requesting administrator privileges...
    powershell -Command "Start-Process cmd -ArgumentList '/c \"%~f0\"' -Verb RunAs"
    exit /b
)

echo.
echo  =========================================
echo   Asset Management Tool - Installer
echo  =========================================
echo.

:: --- Prompt for Location Number ---
:ASK_STORE
set STORE_NUM=
set /p STORE_NUM=Enter Location Number (e.g. 01, 02): 
if "!STORE_NUM!"=="" (
    echo ERROR: Location number cannot be blank.
    goto ASK_STORE
)

:: --- Validate location via PowerShell mapping ---
set STORE_NAME=
for /f "delims=" %%S in ('powershell -NoProfile -Command ^
    "$map = @{ '01'='01 Headquarters'; '02'='02 North Branch'; '03'='03 South Branch'; '04'='04 East Branch'; '05'='05 West Branch' }; $k = '!STORE_NUM!'.ToUpper(); if ($map.ContainsKey($k)) { $map[$k] } else { 'INVALID' }"') do set STORE_NAME=%%S

if "!STORE_NAME!"=="INVALID" (
    echo ERROR: "!STORE_NUM!" is not a recognised location number. Please try again.
    goto ASK_STORE
)

echo.
echo   Confirmed: !STORE_NAME!
echo.

:: --- Validate source files ---
if not exist "%~dp0asset_client.ps1" (
    echo ERROR: asset_client.ps1 not found next to installer.
    pause
    exit /b 1
)

:: --- Create target directory ---
set TARGET=C:\ProgramData\CorpAssetManagement
if not exist "%TARGET%" (
    mkdir "%TARGET%"
    echo Created %TARGET%
)

:: --- Copy files ---
echo Copying deployment files...
xcopy /y "%~dp0asset_client.ps1" "%TARGET%\" >nul
if errorlevel 1 (
    echo ERROR: Failed to copy asset_client.ps1
    pause
    exit /b 1
)

:: --- Write local configuration ---
echo Writing config.ini...
(
    echo STORE_ID=!STORE_NUM!
    echo STORE_NAME=!STORE_NAME!
    echo INSTALLED=%DATE% %TIME%
    echo INSTALLED_BY=%USERNAME%
) > "%TARGET%\config.ini"

:: --- Set permissions (Readable by users, writable by SYSTEM/Admins) ---
icacls "%TARGET%\config.ini" /reset >nul 2>&1
icacls "%TARGET%\config.ini" /inheritance:r /grant "SYSTEM:(F)" /grant "Administrators:(F)" /grant "Users:(R)" >nul 2>&1

:: --- Create Public Desktop shortcut ---
echo Generating Public Desktop shortcut...
powershell -ExecutionPolicy Bypass -Command "$lnk = '%PUBLIC%\Desktop\Register Asset Tag.lnk'; $ps1 = 'C:\ProgramData\CorpAssetManagement\asset_client.ps1'; $s = (New-Object -ComObject WScript.Shell).CreateShortcut($lnk); $s.TargetPath = 'PowerShell.exe'; $s.Arguments = '-NoProfile -ExecutionPolicy Bypass -File \"' + $ps1 + '\" -Elevated'; $s.WorkingDirectory = 'C:\ProgramData\CorpAssetManagement'; $s.IconLocation = 'shell32.dll,43'; $s.Description = 'Register this PC asset tag and sync hardware data'; $s.Save(); $bytes = [System.IO.File]::ReadAllBytes($lnk); $bytes[0x15] = $bytes[0x15] -bor 0x20; [System.IO.File]::WriteAllBytes($lnk, $bytes)"

:: --- Summary ---
echo.
echo  =========================================
echo   Installation complete!
echo.
echo   Location : !STORE_NAME!
echo   Path     : %TARGET%
echo   Shortcut : %PUBLIC%\Desktop\Register Asset Tag.lnk
echo  =========================================
echo.
pause
endlocal