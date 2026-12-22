@echo off
chcp 65001 > nul
setlocal enabledelayedexpansion
cd /d "%~dp0"

REM Version comes from APP_VERSION in TabEx.py (single source)
set VERSION=
for /f "tokens=3 delims= " %%v in ('findstr /b /c:"APP_VERSION = " TabEx.py') do set VERSION=%%v
set VERSION=%VERSION:"=%
if "%VERSION%"=="" set VERSION=unknown

echo ======================================
echo  TabEx v%VERSION% - quick build EXE
echo ======================================
echo.

echo Quick build for daily use: no unit tests, no dependency install, no signing.
echo Use 3_release.bat before publishing a release (full tests + signing).
echo Existing program is kept until the smoke check passes.
echo Close all TabEx windows and stop VS Code F5 sessions before building.
echo The smoke check briefly opens an isolated test window.
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "%~dp0tools\project_python.ps1" -Action BuildQuick
if errorlevel 1 (
    color 4F
    echo.
    echo ================================================================
    echo  BUILD FAILED - check the output and any rollback errors.
    echo  Read the messages above; details: artifacts\release-runtime.json
    echo ================================================================
    pause
    color
    exit /b 1
)

color 2F
echo.
echo ================================================================
echo  BUILD SUCCEEDED - packaging and smoke check passed (tests skipped).
echo    TabEx.exe + TabEx_internal\  in this folder (starts without unpacking)
echo    TabEx.zip               share this file; extract anywhere and run
echo                                  TabEx\TabEx.exe
echo    Runtime report: artifacts\release-runtime.json
echo  Close the old application before starting this release.
echo ================================================================
pause
color
exit /b 0
