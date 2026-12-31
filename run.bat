@echo off
setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0"
title Kolbari dashboard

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
  echo Free-threaded Python 3.13t cannot run this program.
  echo Install regular Python 3.12 and run install.bat again.
  pause
  exit /b 1
)

start "Kolbari dashboard" %PY% kolbari_gui.py
endlocal
