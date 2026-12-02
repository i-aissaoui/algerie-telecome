@echo off
setlocal
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup_electron.ps1"
if errorlevel 1 (
  echo.
  echo ELECTRON SETUP BUILD FAILED. Read the messages above.
  pause
  exit /b 1
)
echo.
echo ELECTRON SETUP READY: SETUP_ELECTRON.exe
pause
endlocal
