@echo off
chcp 65001 >nul 2>&1
setlocal EnableExtensions
rem =============================================================
rem  Universal COM Add-in Registrar for PowerPointAddIn
rem  Registers the VSTO add-in for BOTH Microsoft PowerPoint and WPS Presentation.
rem  Covers HKCU (per-user, no admin needed) and HKLM 32/64-bit (admin).
rem  Usage:
rem    register.bat             register for current user (recommended)
rem    register.bat /all        also write machine-wide 32/64-bit keys (needs admin)
rem    register.bat /uninstall  remove all registrations
rem    register.bat /status     show current registration state
rem =============================================================

set "ROOT=%~dp0"
if "%ROOT:~-1%"=="\" set "ROOT=%ROOT:~0,-1%"
set "NAME=PowerPointAddIn"
set "VSTO=%ROOT%\PowerPointAddIn.vsto"
set "MODE=%~1"

if /I "%MODE%"=="/uninstall" goto :uninstall
if /I "%MODE%"=="/status" goto :status
if /I "%MODE%"=="/all" goto :register_all
goto :register_user

:register_user
echo [Register] Current user (HKCU) - PowerPoint and WPS ...
if not exist "%VSTO%" (
  echo [ERROR] PowerPointAddIn.vsto not found next to this script:
  echo         %VSTO%
  echo         Put this script in the same folder as the built package.
  exit /b 1
)
set "MANIFEST=file:///%VSTO%|vstolocal"
set "PATH_PPT=HKCU\SOFTWARE\Microsoft\Office\PowerPoint\Addins\%NAME%"

reg add "%PATH_PPT%" /f >nul 2>&1
reg add "%PATH_PPT%" /v FriendlyName /t REG_SZ /d "PPT Web Add-in" /f >nul 2>&1
reg add "%PATH_PPT%" /v Description /t REG_SZ /d "Web pages, QR code, symbols, web console and WPS support" /f >nul 2>&1
reg add "%PATH_PPT%" /v LoadBehavior /t REG_DWORD /d 3 /f >nul 2>&1
reg add "%PATH_PPT%" /v CommandLineSafe /t REG_DWORD /d 1 /f >nul 2>&1
reg add "%PATH_PPT%" /v Manifest /t REG_SZ /d "%MANIFEST:\=\\%" /f >nul 2>&1
if errorlevel 1 (echo [X] PowerPoint HKCU registration failed) else (echo [OK] PowerPoint HKCU registration done)

rem WPS Presentation reads the AddinsWL whitelist. Register both known layouts.
set "PATH_WPS=HKCU\SOFTWARE\Kingsoft\Office\WPP\AddinsWL"
reg add "%PATH_WPS%" /v "%NAME%" /t REG_SZ /d "" /f >nul 2>&1
if errorlevel 1 (echo [X] WPS AddinsWL registration failed) else (echo [OK] WPS AddinsWL registration done)

echo.
echo [OK] Per-user registration complete. Restart PowerPoint / WPS Presentation.
exit /b 0

:register_all
call :register_user
echo [Register] Machine-wide (HKLM) 32-bit and 64-bit keys ...
set "MANIFEST=file:///%VSTO%|vstolocal"
reg add "HKLM\SOFTWARE\Microsoft\Office\PowerPoint\Addins\%NAME%" /v FriendlyName /t REG_SZ /d "PPT Web Add-in" /f >nul 2>&1
reg add "HKLM\SOFTWARE\Microsoft\Office\PowerPoint\Addins\%NAME%" /v Description /t REG_SZ /d "Web pages, QR code, symbols, web console and WPS support" /f >nul 2>&1
reg add "HKLM\SOFTWARE\Microsoft\Office\PowerPoint\Addins\%NAME%" /v LoadBehavior /t REG_DWORD /d 3 /f >nul 2>&1
reg add "HKLM\SOFTWARE\Microsoft\Office\PowerPoint\Addins\%NAME%" /v CommandLineSafe /t REG_DWORD /d 1 /f >nul 2>&1
reg add "HKLM\SOFTWARE\Microsoft\Office\PowerPoint\Addins\%NAME%" /v Manifest /t REG_SZ /d "%MANIFEST:\=\\%" /f >nul 2>&1
if errorlevel 1 (echo [!] HKLM 64-bit failed - run as Administrator) else (echo [OK] HKLM 64-bit done)

reg add "HKLM\SOFTWARE\WOW6432Node\Microsoft\Office\PowerPoint\Addins\%NAME%" /v FriendlyName /t REG_SZ /d "PPT Web Add-in" /f >nul 2>&1
reg add "HKLM\SOFTWARE\WOW6432Node\Microsoft\Office\PowerPoint\Addins\%NAME%" /v Description /t REG_SZ /d "Web pages, QR code, symbols, web console and WPS support" /f >nul 2>&1
reg add "HKLM\SOFTWARE\WOW6432Node\Microsoft\Office\PowerPoint\Addins\%NAME%" /v LoadBehavior /t REG_DWORD /d 3 /f >nul 2>&1
reg add "HKLM\SOFTWARE\WOW6432Node\Microsoft\Office\PowerPoint\Addins\%NAME%" /v CommandLineSafe /t REG_DWORD /d 1 /f >nul 2>&1
reg add "HKLM\SOFTWARE\WOW6432Node\Microsoft\Office\PowerPoint\Addins\%NAME%" /v Manifest /t REG_SZ /d "%MANIFEST:\=\\%" /f >nul 2>&1
if errorlevel 1 (echo [!] HKLM 32-bit failed - run as Administrator) else (echo [OK] HKLM 32-bit done)

echo [OK] Machine-wide registration complete.
exit /b 0

:uninstall
echo [Uninstall] Removing all COM add-in registrations ...
reg delete "HKCU\SOFTWARE\Microsoft\Office\PowerPoint\Addins\%NAME%" /f >nul 2>&1
reg delete "HKCU\SOFTWARE\Kingsoft\Office\WPP\AddinsWL" /v "%NAME%" /f >nul 2>&1
reg delete "HKLM\SOFTWARE\Microsoft\Office\PowerPoint\Addins\%NAME%" /f >nul 2>&1
reg delete "HKLM\SOFTWARE\WOW6432Node\Microsoft\Office\PowerPoint\Addins\%NAME%" /f >nul 2>&1
echo [OK] Registration removed. Restart PowerPoint / WPS Presentation.
exit /b 0

:status
echo [Status] PowerPoint (HKCU):
reg query "HKCU\SOFTWARE\Microsoft\Office\PowerPoint\Addins\%NAME%" 2>nul || echo   not registered
echo [Status] WPS (HKCU AddinsWL):
reg query "HKCU\SOFTWARE\Kingsoft\Office\WPP\AddinsWL" /v "%NAME%" 2>nul || echo   not registered
echo [Status] PowerPoint (HKLM 64):
reg query "HKLM\SOFTWARE\Microsoft\Office\PowerPoint\Addins\%NAME%" 2>nul || echo   not registered
echo [Status] PowerPoint (HKLM 32):
reg query "HKLM\SOFTWARE\WOW6432Node\Microsoft\Office\PowerPoint\Addins\%NAME%" 2>nul || echo   not registered
exit /b 0
