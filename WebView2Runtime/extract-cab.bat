@echo off
setlocal EnableExtensions
rem Extract a WebView2 fixed-version CAB into Win7_109 or Win7Plus.
rem Usage: extract-cab.bat "C:\path\runtime.cab" win7|win7plus

if "%~2"=="" goto usage
set "CAB=%~1"
set "WHICH=%~2"
if not exist "%CAB%" goto nocab

if /I "%WHICH%"=="win7" (
  set "DEST=%~dp0Win7_109"
) else if /I "%WHICH%"=="win7plus" (
  set "DEST=%~dp0Win7Plus"
) else (
  goto usage
)

if not exist "%DEST%" mkdir "%DEST%"
echo [1/3] Expanding CAB to %DEST% ...
expand -F:* "%CAB%" "%DEST%"
if errorlevel 1 goto fail

echo [2/3] Verifying runtime files ...
if exist "%DEST%\msedgewebview2.exe" goto acl
for /d %%D in ("%DEST%\*") do (
  if exist "%%~fD\msedgewebview2.exe" set "DEST=%%~fD"
)
if not exist "%DEST%\msedgewebview2.exe" (
  if not exist "%DEST%\WebView2Loader.dll" goto verifyfail
)

:acl
echo [3/3] Granting AppContainer ACL ...
icacls "%DEST%" /grant "*S-1-15-2-1:(RX)" /T /C >nul 2>&1
icacls "%DEST%" /grant "*S-1-15-2-2:(RX)" /T /C >nul 2>&1
echo [OK] Runtime ready: %DEST%
exit /b 0

:nocab
echo [ERROR] CAB not found: %CAB%
exit /b 1

:verifyfail
echo [ERROR] msedgewebview2.exe not found after expansion.
exit /b 1

:fail
echo [ERROR] expand.exe failed.
exit /b 1

:usage
echo Usage: extract-cab.bat "C:\path\Microsoft.WebView2.FixedVersionRuntime.<ver>.cab" win7^|win7plus
exit /b 1
