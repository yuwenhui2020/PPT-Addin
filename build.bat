@echo off
setlocal EnableExtensions
rem ---------------------------------------------------------------
rem Quick build for PowerPointAddIn (VSTO / .NET Framework 4.6.2)
rem Usage: build.bat [Debug|Release]     default: Release
rem 1) Build VSTO + SetupManager + portable silently (no pdb, no warnings)
rem 2) Stage a clean package into tmp\build\<Configuration>
rem 3) Refresh ready-to-ship folders: 编译好的成品\vsto安装包插件 and 编译好的成品\Portable便携版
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

rem Common switches: no debug symbols, suppress warnings, quiet output.
rem Real compile errors are still emitted and still fail the build via errorlevel.
set "MSBUILD_ARGS=/t:Build /p:Configuration=%CONFIG% /p:DebugType=None /p:DebugSymbols=false /p:WarningLevel=0 /v:quiet /nologo"

echo [1/8] Locating MSBuild ...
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

echo [2/8] Checking NuGet packages ...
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

echo [3/8] Building %CONFIG% configuration ...
set "SLN="
for /f "delims=" %%S in ('dir /b /a-d "%ROOT%\*.sln" 2^>nul') do (
  if not defined SLN set "SLN=%ROOT%\%%S"
)
if not defined SLN (
  echo [ERROR] No .sln file found in %ROOT%
  exit /b 1
)
"%MSBUILD%" "%SLN%" %MSBUILD_ARGS% /p:Platform="Any CPU" /p:AutoIncrementApplicationRevision=false /m
if errorlevel 1 (
  echo [ERROR] Build failed.
  exit /b 1
)

echo [4/8] Building SetupManager ...
if exist "%ROOT%\SetupManager\SetupManager.csproj" (
  "%MSBUILD%" "%ROOT%\SetupManager\SetupManager.csproj" %MSBUILD_ARGS%
  if errorlevel 1 (
    echo [ERROR] SetupManager build failed.
    exit /b 1
  )
)

echo [5/8] Building portable edition ...
if exist "%ROOT%\Portable\PPTAddinPortable.csproj" (
  "%MSBUILD%" "%ROOT%\Portable\PPTAddinPortable.csproj" %MSBUILD_ARGS%
  if errorlevel 1 (
    echo [ERROR] Portable build failed.
    exit /b 1
  )
)

echo [6/8] Staging clean output into tmp\build\%CONFIG% ...
set "OUT=%ROOT%\bin\%CONFIG%\"
if not exist "%OUT%PowerPointAddIn.dll" (
  echo [ERROR] Expected output not found: %OUT%PowerPointAddIn.dll
  exit /b 1
)
set "STAGE=%ROOT%\tmp\build\%CONFIG%"
set "VERSION="
for /f "usebackq delims=" %%V in ("%ROOT%\version.md") do if not defined VERSION set "VERSION=%%V"
if not defined VERSION set "VERSION=1.0.0.11"
if exist "%STAGE%" rmdir /S /Q "%STAGE%"
if not exist "%STAGE%" mkdir "%STAGE%"
if exist "%ROOT%\bin\Debug\" xcopy /Y /E /I /Q "%ROOT%\bin\Debug\*" "%STAGE%\" >nul
xcopy /Y /E /I /Q "%OUT%*.*" "%STAGE%\" >nul
for /f "delims=" %%E in ('dir /b /a-d "%ROOT%\SetupManager\bin\%CONFIG%\*.exe" 2^>nul') do copy /Y "%ROOT%\SetupManager\bin\%CONFIG%\%%E" "%STAGE%\" >nul
if exist "%ROOT%\SetupManager\update.json.template" copy /Y "%ROOT%\SetupManager\update.json.template" "%STAGE%\update.json" >nul
set "PORTABLE_OUT=%ROOT%\Portable\bin\%CONFIG%\"
if exist "%PORTABLE_OUT%PPTAddinPortable.exe" (
  if not exist "%STAGE%\protable" mkdir "%STAGE%\protable"
  xcopy /Y /E /I /Q "%PORTABLE_OUT%*.*" "%STAGE%\protable\" >nul
  if exist "%ROOT%\icon.ico" copy /Y "%ROOT%\icon.ico" "%STAGE%\protable\ico.ico" >nul
  if exist "%ROOT%\Portable\webview2-portable.config" copy /Y "%ROOT%\Portable\webview2-portable.config" "%STAGE%\protable\webview2-portable.config" >nul
  if exist "%ROOT%\WebView2Runtime" xcopy /Y /E /I /Q "%ROOT%\WebView2Runtime\*" "%STAGE%\protable\WebView2Runtime\" >nul
)
if exist "%ROOT%\register-com-addin.bat" copy /Y "%ROOT%\register-com-addin.bat" "%STAGE%\" >nul
if not exist "%STAGE%\runtime" mkdir "%STAGE%\runtime"
if exist "%ROOT%\packages\NDP462-KB3151800-x86-x64-AllOS-ENU.exe" copy /Y "%ROOT%\packages\NDP462-KB3151800-x86-x64-AllOS-ENU.exe" "%STAGE%\runtime\" >nul
if exist "%ROOT%\bin\Debug\MicrosoftEdgeWebview2Setup.exe" copy /Y "%ROOT%\bin\Debug\MicrosoftEdgeWebview2Setup.exe" "%STAGE%\runtime\" >nul
if exist "%ROOT%\WebView2Runtime" xcopy /Y /E /I /Q "%ROOT%\WebView2Runtime\*" "%STAGE%\WebView2Runtime\" >nul
rem Remove the legacy standalone viewer folder copied from bin\Debug - it is not part of this add-in package.
for /d %%D in ("%STAGE%\仅放映独立程序*") do rmdir /S /Q "%%D" >nul 2>&1
rem Strip any debug symbol files leaked from bin\Debug or tooling.
call :STRIP_DEBUG "%STAGE%"

echo [7/8] Refreshing ready-to-ship folders under 编译好的成品 ...
set "FINISHED=%ROOT%\编译好的成品"
set "FIN_VSTO=%FINISHED%\vsto安装包插件"
set "FIN_PORT=%FINISHED%\Portable便携版"
if not exist "%FIN_VSTO%" mkdir "%FIN_VSTO%"
if not exist "%FIN_PORT%" mkdir "%FIN_PORT%"
call :CLEAR_DIR "%FIN_VSTO%"
call :CLEAR_DIR "%FIN_PORT%"
xcopy /Y /E /I /Q "%STAGE%\*" "%FIN_VSTO%\" >nul
if exist "%FIN_VSTO%\protable" rmdir /S /Q "%FIN_VSTO%\protable" >nul 2>&1
if exist "%STAGE%\protable" xcopy /Y /E /I /Q "%STAGE%\protable\*" "%FIN_PORT%\" >nul
if errorlevel 1 (
  echo [ERROR] Failed to refresh portable package. Close PPTAddinPortable.exe and retry.
  exit /b 1
)
call :STRIP_DEBUG "%FIN_VSTO%"
call :STRIP_DEBUG "%FIN_PORT%"

echo [8/8] Creating release ZIP archives ...
set "ZIP_VSTO=%FINISHED%\PPTAddin-VSTO-v%VERSION%.zip"
set "ZIP_PORT=%FINISHED%\PPTAddinPortable-v%VERSION%.zip"
set "ZIP_PORT_LATEST=%FINISHED%\PPTAddinPortable.zip"
del /Q "%FINISHED%\PPTAddin-VSTO-v*.zip" "%FINISHED%\PPTAddinPortable-v*.zip" "%ZIP_PORT_LATEST%" >nul 2>&1
powershell -NoProfile -ExecutionPolicy Bypass -Command "Compress-Archive -Path '%FIN_VSTO%\*' -DestinationPath '%ZIP_VSTO%' -Force"
if errorlevel 1 (
  echo [ERROR] Failed to zip VSTO package.
  exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -Command "Compress-Archive -Path '%FIN_PORT%\*' -DestinationPath '%ZIP_PORT%' -Force"
if errorlevel 1 (
  echo [ERROR] Failed to zip portable package.
  exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -Command "Compress-Archive -Path '%FIN_PORT%\*' -DestinationPath '%ZIP_PORT_LATEST%' -Force"
if errorlevel 1 (
  echo [ERROR] Failed to zip latest portable package.
  exit /b 1
)

echo.
echo [OK] Build succeeded - no debug files, warnings suppressed.
echo      Binaries      : %OUT%
echo      Package       : %STAGE%
echo      Ready to ship : %FINISHED%
echo      ZIP packages  : %ZIP_VSTO%
echo                      %ZIP_PORT%
exit /b 0

:CLEAR_DIR
setlocal
set "D=%~1"
for /f "delims=" %%P in ('dir /b /a-d "%D%" 2^>nul') do del /Q "%D%\%%P" >nul 2>&1
for /d %%D in ("%D%\*") do rmdir /S /Q "%%D" >nul 2>&1
endlocal
goto :eof

:STRIP_DEBUG
setlocal
set "D=%~1"
for %%X in (pdb ilk idb) do (
  for /f "delims=" %%P in ('dir /s /b "%D%\*.%%X" 2^>nul') do del /Q "%%P" >nul 2>&1
)
endlocal
goto :eof
