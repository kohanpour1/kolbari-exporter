@echo off
cd /d "%~dp0"
chcp 65001 >nul
title Kolbari exporter

where py >nul 2>&1
if %errorlevel%==0 (
  set "PY=py -3"
) else (
  set "PY=python"
)

%PY% --version >nul 2>&1
if errorlevel 1 (
  echo Python was not found. Install Python 3.10+ and run install.bat
  pause
  exit /b 1
)

%PY% -c "import playwright,pandas,rich" >nul 2>&1
if errorlevel 1 (
  echo Packages are missing. Run install.bat first.
  pause
  exit /b 1
)

%PY% kolbari_scraper.py
echo.
pause
