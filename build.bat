@echo off
setlocal EnableExtensions
rem ---------------------------------------------------------------
rem Quick build for PowerPointAddIn (VSTO / .NET Framework 4.6.2)
rem Usage: build.bat [Debug|Release]     default: Release
rem Build result is staged into tmp\build\<Configuration>
rem ---------------------------------------------------------------

set "ROOT=%~dp0"
if "%ROOT:~-1%"=="\" set "ROOT=%ROOT:~0,-1%"

set "CONFIG=%~1"
if not defined CONFIG set "CONFIG=Release"
if /I not "%CONFIG%"=="Debug" if /I not "%CONFIG%"=="Release" (
  echo [ERROR] Invalid configuration: %CONFIG%
  echo Usage: build.bat [Debug^|Release]
  exit /b 1
)

if not exist "%ROOT%\tmp" mkdir "%ROOT%\tmp" 2>nul

echo [1/6] Locating MSBuild ...
set "MSBUILD="
set "VSWHERE=%ProgramFiles(x86)%\Microsoft Visual Studio\Installer\vswhere.exe"
if exist "%VSWHERE%" (
  for /f "usebackq delims=" %%i in (`"%VSWHERE%" -latest -products * -requires Microsoft.Component.MSBuild -find MSBuild\Current\Bin\MSBuild.exe`) do (
    if not defined MSBUILD set "MSBUILD=%%i"
  )
)
for %%E in (Enterprise Professional Community BuildTools) do (
  if not defined MSBUILD if exist "%ProgramFiles%\Microsoft Visual Studio\2022\%%E\MSBuild\Current\Bin\MSBuild.exe" (
    set "MSBUILD=%ProgramFiles%\Microsoft Visual Studio\2022\%%E\MSBuild\Current\Bin\MSBuild.exe"
  )
)
if not defined MSBUILD (
  for /f "delims=" %%i in ('where msbuild 2^>nul') do (
    if not defined MSBUILD set "MSBUILD=%%i"
  )
)
if not defined MSBUILD (
  echo [ERROR] MSBuild not found. Install Visual Studio 2022 with the MSBuild component.
  exit /b 1
)
echo       %MSBUILD%

echo [2/6] Checking NuGet packages ...
if not exist "%ROOT%\packages\Microsoft.Web.WebView2.1.0.3351.48\build\Microsoft.Web.WebView2.targets" (
  echo       Restoring missing packages ...
  set "NUGET="
  if exist "%ProgramFiles%\NuGet\nuget.exe" set "NUGET=%ProgramFiles%\NuGet\nuget.exe"
  if not defined NUGET (
    for /f "delims=" %%i in ('where nuget 2^>nul') do (
      if not defined NUGET set "NUGET=%%i"
    )
  )
  if not defined NUGET (
    echo [ERROR] NuGet packages are missing and nuget.exe was not found.
    exit /b 1
  )
  "%NUGET%" restore "%ROOT%\packages.config" -PackagesDirectory "%ROOT%\packages" -NonInteractive
  if errorlevel 1 (
    echo [ERROR] NuGet restore failed.
    exit /b 1
  )
)

echo [3/6] Building %CONFIG% configuration ...
set "SLN="
for /f "delims=" %%S in ('dir /b /a-d "%ROOT%\*.sln" 2^>nul') do (
  if not defined SLN set "SLN=%ROOT%\%%S"
)
if not defined SLN (
  echo [ERROR] No .sln file found in %ROOT%
  exit /b 1
)
rem AutoIncrementApplicationRevision is disabled so the build does not modify the tracked .csproj
"%MSBUILD%" "%SLN%" /t:Build /p:Configuration=%CONFIG% /p:Platform="Any CPU" /p:AutoIncrementApplicationRevision=false /v:minimal /nologo /m
if errorlevel 1 (
  echo [ERROR] Build failed.
  exit /b 1
)

echo [4/6] Building SetupManager (installer / uninstaller / updater) ...
if exist "%ROOT%\SetupManager\SetupManager.csproj" (
  "%MSBUILD%" "%ROOT%\SetupManager\SetupManager.csproj" /t:Build /p:Configuration=%CONFIG% /v:minimal /nologo
  if errorlevel 1 (
    echo [ERROR] SetupManager build failed.
    exit /b 1
  )
) else (
  echo       [!] SetupManager project not found, skipping.
)

echo [5/6] Building portable edition (no VSTO registration required) ...
if exist "%ROOT%\Portable\PPTAddinPortable.csproj" (
  "%MSBUILD%" "%ROOT%\Portable\PPTAddinPortable.csproj" /t:Build /p:Configuration=%CONFIG% /v:minimal /nologo
  if errorlevel 1 (
    echo [ERROR] Portable build failed.
    exit /b 1
  )
) else (
  echo       [!] Portable project not found, skipping.
)

echo [6/6] Staging output into tmp\build\%CONFIG% ...
set "OUT=%ROOT%\bin\%CONFIG%\"
if not exist "%OUT%PowerPointAddIn.dll" (
  echo [ERROR] Expected output not found: %OUT%PowerPointAddIn.dll
  exit /b 1
)
set "STAGE=%ROOT%\tmp\build\%CONFIG%"
if exist "%STAGE%" rmdir /S /Q "%STAGE%"
if not exist "%STAGE%" mkdir "%STAGE%"
rem Keep the installer helpers from bin\Debug, then overlay the freshly built binaries
if exist "%ROOT%\bin\Debug\" xcopy /Y /E /I /Q "%ROOT%\bin\Debug\*" "%STAGE%\" >nul
xcopy /Y /E /I /Q "%OUT%*.*" "%STAGE%\" >nul
rem SetupManager (install / uninstall / repair / A-B update) goes to package root
if exist "%ROOT%\SetupManager\bin\%CONFIG%\SetupManager.exe" copy /Y "%ROOT%\SetupManager\bin\%CONFIG%\SetupManager.exe" "%STAGE%\" >nul
if exist "%ROOT%\SetupManager\update.json.template" copy /Y "%ROOT%\SetupManager\update.json.template" "%STAGE%\update.json" >nul
rem Portable edition lives in its own "protable" folder under pptaddin, so users can
rem tell it apart from the VSTO-registered edition at a glance.
set "PORTABLE_OUT=%ROOT%\Portable\bin\%CONFIG%\"
if exist "%PORTABLE_OUT%PPTAddinPortable.exe" (
  if not exist "%STAGE%\protable" mkdir "%STAGE%\protable"
  xcopy /Y /E /I /Q "%PORTABLE_OUT%*.*" "%STAGE%\protable\" >nul
  if exist "%ROOT%\icon.ico" copy /Y "%ROOT%\icon.ico" "%STAGE%\protable\ico.ico" >nul
  rem Config file lets users pick a custom WebView2 folder without reinstalling.
  if exist "%ROOT%\Portable\webview2-portable.config" copy /Y "%ROOT%\Portable\webview2-portable.config" "%STAGE%\protable\webview2-portable.config" >nul
  rem Fixed-version WebView2 runtime is optional; when present, bundle a copy inside
  rem protable so the portable edition works without any system WebView2 install.
  if exist "%ROOT%\WebView2Runtime" xcopy /Y /E /I /Q "%ROOT%\WebView2Runtime\*" "%STAGE%\protable\WebView2Runtime\" >nul
) else (
  echo       [!] Portable binary not found, protable folder skipped.
)
rem Universal COM registrar (PowerPoint + WPS) goes with the package
if exist "%ROOT%\register-com-addin.bat" copy /Y "%ROOT%\register-com-addin.bat" "%STAGE%\" >nul
rem Bundle available runtime installers under runtime\ so the offline installer works
if not exist "%STAGE%\runtime" mkdir "%STAGE%\runtime"
if exist "%ROOT%\packages\NDP462-KB3151800-x86-x64-AllOS-ENU.exe" copy /Y "%ROOT%\packages\NDP462-KB3151800-x86-x64-AllOS-ENU.exe" "%STAGE%\runtime\" >nul
if exist "%ROOT%\bin\Debug\MicrosoftEdgeWebview2Setup.exe" copy /Y "%ROOT%\bin\Debug\MicrosoftEdgeWebview2Setup.exe" "%STAGE%\runtime\" >nul
rem Portable WebView2 fixed-version runtime: bundle it when present so the package
rem works on machines with no system WebView2 (esp. Win7/8/8.1 limited to 109).
if exist "%ROOT%\WebView2Runtime" xcopy /Y /E /I /Q "%ROOT%\WebView2Runtime\*" "%STAGE%\WebView2Runtime\" >nul

echo.
echo [OK] Build succeeded.
echo      Binaries : %OUT%
echo      Package  : %STAGE%
exit /b 0
