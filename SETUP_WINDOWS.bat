@echo off
setlocal
cd /d "%~dp0"
echo ======================================================
echo  SETUP Fiches ALGERIE TELECOM - Windows one-click setup
echo ======================================================
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup_windows.ps1"
if errorlevel 1 (
  echo.
  echo SETUP FAILED. Read the messages above.
  pause
  exit /b 1
)
echo.
echo Building the Electron setup executable...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup_electron.ps1"
if errorlevel 1 (
  echo.
  echo ELECTRON SETUP BUILD FAILED. Read the messages above.
  pause
  exit /b 1
)
echo.
echo SETUP OK. Starting the application...
call "%~dp0RUN_WINDOWS.bat"
endlocal
