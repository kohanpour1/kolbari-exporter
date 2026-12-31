@echo off
cd /d "%~dp0"
title Kolbari exporter - install

echo.
echo ============================================
echo   Install prerequisites (run this once)
echo ============================================
echo.

where py >nul 2>&1
if %errorlevel%==0 (
  set "PY=py -3"
) else (
  set "PY=python"
)

echo Using: %PY%
echo.

%PY% --version
if errorlevel 1 (
  echo.
  echo Python was not found.
  echo Install Python 3.10 or newer from https://www.python.org/downloads/
  echo During setup, check "Add python.exe to PATH".
  echo Then run this file again.
  pause
  exit /b 1
)

echo.
echo [1/3] Upgrading pip...
%PY% -m pip install --upgrade pip
if errorlevel 1 (
  echo pip upgrade failed.
  pause
  exit /b 1
)

echo.
echo [2/3] Installing Python packages...
%PY% -m pip install -r requirements.txt
if errorlevel 1 (
  echo Package install failed.
  pause
  exit /b 1
)

echo.
echo [3/3] Browser download is skipped.
echo Playwright CDN is blocked in some regions.
echo The program uses Microsoft Edge or Google Chrome already installed on this PC.
echo.

echo ============================================
echo   Install finished.
echo   Next: double-click run.bat
echo ============================================
echo.
pause
