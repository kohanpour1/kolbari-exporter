@echo off
setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0"
title Kolbari exporter - install

echo.
echo ============================================
echo   Install prerequisites (run this once)
echo ============================================
echo.

set "PY="
py -3.12 -c "import sys" >nul 2>&1
if not errorlevel 1 set "PY=py -3.12"

if not defined PY (
  py -3.11 -c "import sys" >nul 2>&1
  if not errorlevel 1 set "PY=py -3.11"
)

if not defined PY (
  if exist "%LOCALAPPDATA%\Programs\Python\Python313\python.exe" (
    "%LOCALAPPDATA%\Programs\Python\Python313\python.exe" -c "import sys; raise SystemExit(1 if sys.executable.lower().endswith('t.exe') or getattr(sys,'abiflags','')=='t' else 0)" >nul 2>&1
    if not errorlevel 1 set "PY=%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
  )
)

if not defined PY (
  py -3 -c "import sys; raise SystemExit(1 if sys.executable.lower().endswith('t.exe') or getattr(sys,'abiflags','')=='t' else 0)" >nul 2>&1
  if not errorlevel 1 set "PY=py -3"
)

if not defined PY (
  echo.
  echo Free-threaded Python 3.13t was found. Playwright cannot use it.
  echo Install regular Python 3.12 from https://www.python.org/downloads/
  echo Do NOT check free-threaded. DO check Add python.exe to PATH.
  echo Then run this file again.
  echo.
  pause
  exit /b 1
)

echo Using: %PY%
echo.
%PY% --version
if errorlevel 1 (
  echo Python was not found.
  pause
  exit /b 1
)

echo.
echo [1/2] Installing Python packages...
%PY% -m pip install --upgrade pip
%PY% -m pip install -r requirements.txt
if errorlevel 1 (
  echo Package install failed.
  pause
  exit /b 1
)

echo.
echo [2/2] Browser check. The program opens Microsoft Edge.
echo Chromium download is optional and often blocked in Iran.
echo.
echo ============================================
echo   Install finished.
echo   Next: double-click run.bat
echo ============================================
echo.
pause
endlocal
