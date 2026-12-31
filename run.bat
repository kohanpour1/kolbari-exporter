@echo off
cd /d "%~dp0"
chcp 65001 >nul
title Kolbari exporter

py -3 kolbari_scraper.py
if errorlevel 1 (
  echo.
  echo The program stopped with an error. Read the message above.
)
echo.
pause
