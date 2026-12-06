@echo off
setlocal EnableExtensions EnableDelayedExpansion
title Office Tabs - Build and Install
cd /d "%~dp0"

rem ============================================================
rem  One-click: build (Release) + register the add-in.
rem  Needs Visual Studio (any edition) or the .NET Framework
rem  build tools. Keep this folder where it is after installing:
rem  the add-in is registered by the path of the built DLL.
rem ============================================================

rem ---- 1. administrator rights (needed to register the add-in) ----
net session >nul 2>&1
if errorlevel 1 (
    echo Asking for administrator rights...
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)

rem ---- 2. Excel / Word / PowerPoint must be closed ----
:checkoffice
set "OPEN="
for %%P in (EXCEL.EXE WINWORD.EXE POWERPNT.EXE) do (
    tasklist /FI "IMAGENAME eq %%P" 2>nul | find /I "%%P" >nul && set "OPEN=!OPEN! %%P"
)
if defined OPEN (
    echo.
    echo Close these programs first (save your work):!OPEN!
    echo Then press any key to continue.
    pause >nul
    goto checkoffice
)

rem ---- 3. find MSBuild ----
set "MSBUILD="
set "VSWHERE=%ProgramFiles(x86)%\Microsoft Visual Studio\Installer\vswhere.exe"
if exist "%VSWHERE%" (
    for /f "usebackq delims=" %%I in (`"%VSWHERE%" -latest -products * -requires Microsoft.Component.MSBuild -find MSBuild\**\Bin\MSBuild.exe`) do set "MSBUILD=%%I"
)
if not defined MSBUILD if exist "%windir%\Microsoft.NET\Framework64\v4.0.30319\MSBuild.exe" set "MSBUILD=%windir%\Microsoft.NET\Framework64\v4.0.30319\MSBuild.exe"
if not defined MSBUILD (
    echo.
    echo MSBuild was not found. Install Visual Studio with the
    echo ".NET desktop development" workload, then run this file again.
    pause
    exit /b 1
)
echo Using MSBuild: %MSBUILD%

rem ---- 4. build ----
echo.
echo Building (Release)... this takes a few seconds.
"%MSBUILD%" "%~dp0src\OfficeTabsAddin.sln" /t:Rebuild /p:Configuration=Release "/p:Platform=Any CPU" /v:minimal /nologo > "%~dp0build.log" 2>&1
if errorlevel 1 (
    echo.
    echo BUILD FAILED. Last lines of build.log:
    echo ------------------------------------------------------------
    powershell -NoProfile -Command "Get-Content -LiteralPath '%~dp0build.log' -Tail 25"
    echo ------------------------------------------------------------
    echo Send the file build.log (in this folder^) to Claude.
    pause
    exit /b 1
)

set "DLL=%~dp0src\OfficeTabsAddin\bin\Release\OfficeTabsAddin.dll"
if not exist "%DLL%" (
    echo.
    echo The build said OK but the DLL is missing:
    echo %DLL%
    pause
    exit /b 1
)

set "VER="
for /f "usebackq delims=" %%V in (`powershell -NoProfile -Command "(Get-Item -LiteralPath '%DLL%').VersionInfo.FileVersion"`) do set "VER=%%V"
echo Built version: %VER%

rem ---- 5. install ----
echo.
echo Registering the add-in...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install\Install.ps1" -DllPath "%DLL%"
if errorlevel 1 (
    echo.
    echo INSTALL FAILED. Copy the red text above and send it to Claude.
    pause
    exit /b 1
)

echo.
echo ============================================================
echo  Done. Built and registered version %VER%.
echo  Open Excel: Office Tabs - Options must show %VER%.
echo ============================================================
pause
exit /b 0
