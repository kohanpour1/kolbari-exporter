@echo off
setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0"
chcp 65001 >nul
title Kolbari exporter

set "PY="

REM Prefer Python 3.12 or 3.11. Free-threaded 3.13t cannot run Playwright.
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
  echo This PC is using free-threaded Python 3.13t.
  echo Playwright cannot run on it.
  echo.
  echo Install regular Python 3.12 from:
  echo   https://www.python.org/downloads/
  echo During setup:
  echo   - do NOT check free-threaded
  echo   - DO check Add python.exe to PATH
  echo Then run install.bat again.
  echo.
  pause
  exit /b 1
)

echo Using: %PY%
%PY% kolbari_scraper.py
if errorlevel 1 (
  echo.
  echo The program stopped with an error. Read the message above.
)
echo.
pause
endlocal
