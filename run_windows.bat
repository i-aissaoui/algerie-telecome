@echo off
setlocal EnableDelayedExpansion
cd /d "%~dp0"

set "EXE=%~dp0dist_windows\fiches_at.exe"
if not exist "%EXE%" (
  echo Executable introuvable. Lancez SETUP_WINDOWS.bat d'abord.
  pause
  exit /b 1
)

set "PATH=%~dp0tools\python;%PATH%"
set "LUALATEX_DIR="
if exist "%~dp0tools\lualatex_path.txt" (
  set /p LUALATEX_EXE=<"%~dp0tools\lualatex_path.txt"
  if defined LUALATEX_EXE for %%F in ("!LUALATEX_EXE!") do set "LUALATEX_DIR=%%~dpF"
)
for /f "delims=" %%L in ('where /r "%~dp0tools\miktex" lualatex.exe 2^>nul') do set "LUALATEX_DIR=%%~dpL"
if defined LUALATEX_DIR set "PATH=!LUALATEX_DIR!;%PATH%"

where lualatex >nul 2>nul
if errorlevel 1 (
  echo LuaLaTeX portable introuvable. Lancez SETUP_WINDOWS.bat d'abord.
  pause
  exit /b 1
)

netstat -ano | findstr ":5000" >nul
if not errorlevel 1 (
  start "" http://127.0.0.1:5000
  endlocal
  exit /b 0
)

start "Fiches Alg Telecom" /D "%~dp0dist_windows" "%EXE%"
timeout /t 4 >nul
start "" http://127.0.0.1:5000
endlocal
