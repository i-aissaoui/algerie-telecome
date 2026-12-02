@echo off
setlocal
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup_windows.ps1"
if errorlevel 1 (
  echo.
  echo SETUP EXE BUILD FAILED. Read the messages above.
  pause
  exit /b 1
)
echo.
echo SETUP EXE READY: dist_setup\SETUP_WINDOWS.exe
pause
endlocal
