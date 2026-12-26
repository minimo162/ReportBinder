@echo off
setlocal
set "RB_LAUNCHER=%~dp0app\launch.ps1"
set "RB_POWERSHELL=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"

if not exist "%RB_LAUNCHER%" (
  echo ReportBinder launcher was not found:
  echo "%RB_LAUNCHER%"
  if not "%RB_NO_PAUSE%"=="1" pause
  exit /b 1
)
if not exist "%RB_POWERSHELL%" set "RB_POWERSHELL=powershell.exe"

rem launch.ps1 prints the startup message here and returns once the browser is open.
rem The app itself runs in a separate hidden process, so no window is left behind.
start "" /b /wait "%RB_POWERSHELL%" -NoProfile -ExecutionPolicy Bypass -File "%RB_LAUNCHER%"
if errorlevel 1 (
  echo ReportBinder could not be started.
  if not "%RB_NO_PAUSE%"=="1" pause
  exit /b 1
)
exit /b 0
