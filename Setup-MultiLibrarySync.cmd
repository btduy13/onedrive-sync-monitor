@echo off
setlocal
cd /d "%~dp0"
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "%~dp0Setup-MultiLibrarySync.ps1"
set "SETUP_EXIT=%ERRORLEVEL%"
if not "%SETUP_EXIT%"=="0" (
  echo Setup failed with exit code %SETUP_EXIT%. Review the error above or installer.log for details. 1>&2
  exit /b %SETUP_EXIT%
)
exit /b 0
