@echo off
setlocal
set "EXE="
if defined HAUT_PYTHON set "EXE=%HAUT_PYTHON%"
if not defined EXE for /f "delims=" %%P in ('powershell.exe -NoProfile -Command "Get-Process -Name WorkBuddy-app -ErrorAction SilentlyContinue | Where-Object Path | Select-Object -First 1 -ExpandProperty Path"') do if exist "%%~dpPresources\vendor\python\python.exe" set "EXE=%%~dpPresources\vendor\python\python.exe"
if not defined EXE for /d %%D in ("D:\Workbuddy\versions\*") do if exist "%%~fD\resources\vendor\python\python.exe" set "EXE=%%~fD\resources\vendor\python\python.exe"
if not defined EXE set "EXE=python"
"%EXE%" -X utf8 -B "%~dp0tools.py" %*
exit /b %errorlevel%
