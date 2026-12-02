@echo off
setlocal
cd /d "%~dp0"

echo Preparing Python, MiKTeX, backend and Electron payload...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup_windows.ps1"
if errorlevel 1 goto fail
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup_electron.ps1"
if errorlevel 1 goto fail

if exist "%~dp0.venv\Scripts\python.exe" (
  set "PY_CMD="%~dp0.venv\Scripts\python.exe""
) else (
  set "PY_CMD=py -3"
)

%PY_CMD% -m pip install --upgrade pip pyinstaller
if errorlevel 1 goto fail

%PY_CMD% -m PyInstaller --clean --noconfirm --distpath "%~dp0dist_single" "%~dp0setup_exe.spec"
if errorlevel 1 goto fail

copy /Y "%~dp0dist_single\Fiches_Alg_Telecom.exe" "%~dp0Fiches_Alg_Telecom.exe" >nul
echo.
echo DONE: %~dp0Fiches_Alg_Telecom.exe
echo Copy only this EXE to another Windows PC and run it.
pause
exit /b 0

:fail
echo.
echo BUILD FAILED. Read the messages above.
pause
exit /b 1
