@echo off
setlocal
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup_windows.ps1"
if errorlevel 1 (
  echo.
  echo BUILD FAILED. Read the messages above.
  pause
  exit /b 1
)
echo.
echo BUILD OK. Executable: dist_windows\fiches_at.exe
pause
endlocal
