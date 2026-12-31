@echo off
setlocal EnableExtensions EnableDelayedExpansion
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
echo [1/2] Installing Python packages...
%PY% -m pip install --upgrade pip
%PY% -m pip install -r requirements.txt
if errorlevel 1 (
  echo Package install failed.
  pause
  exit /b 1
)

echo.
echo [2/2] Chromium from mirrors. The program itself opens Microsoft Edge.
echo.

set "OK=0"
for %%H in (
  "https://cdn.npmmirror.com/binaries/playwright"
  "https://npmmirror.com/mirrors/playwright"
  "https://registry.npmmirror.com/-/binary/playwright"
) do (
  if "!OK!"=="0" (
    echo Playwright host %%~H
    set "PLAYWRIGHT_DOWNLOAD_HOST=%%~H"
    set "PLAYWRIGHT_CHROMIUM_DOWNLOAD_HOST=%%~H"
    %PY% -m playwright install chromium
    if not errorlevel 1 set "OK=1"
  )
)

set "DEST=%USERPROFILE%\AppData\Local\ms-playwright\chromium-1255"
set "ZIP=%TEMP%\chrome-win64-playwright.zip"
if not exist "%DEST%" mkdir "%DEST%"

if exist "%DEST%\chrome-win64\chrome.exe" set "OK=1"

if "!OK!"=="0" (
  for %%U in (
    "https://cdn.npmmirror.com/binaries/playwright/builds/cft/159.0.8154.6/win64/chrome-win64.zip"
    "https://npmmirror.com/mirrors/playwright/builds/cft/159.0.8154.6/win64/chrome-win64.zip"
    "https://registry.npmmirror.com/-/binary/playwright/builds/cft/159.0.8154.6/win64/chrome-win64.zip"
    "https://cdn.npmmirror.com/binaries/chrome-for-testing/159.0.8154.6/win64/chrome-win64.zip"
  ) do (
    if not exist "%DEST%\chrome-win64\chrome.exe" (
      echo Direct download %%~U
      if exist "%ZIP%" del /f /q "%ZIP%"
      curl.exe -L --fail --retry 2 --connect-timeout 20 --max-time 900 -o "%ZIP%" "%%~U"
      if exist "%ZIP%" (
        for %%A in ("%ZIP%") do set "ZSIZE=%%~zA"
        if !ZSIZE! LSS 1000000 (
          echo Mirror did not return the browser archive.
          del /f /q "%ZIP%"
        ) else (
          powershell -NoProfile -Command "try { Expand-Archive -Path '%ZIP%' -DestinationPath '%DEST%' -Force; exit 0 } catch { exit 1 }"
          if exist "%DEST%\chrome-win64\chrome.exe" (
            echo ok> "%DEST%\INSTALLATION_COMPLETE"
            set "OK=1"
            echo Chromium downloaded.
          )
          del /f /q "%ZIP%"
        )
      ) else (
        echo Download failed. Next mirror...
      )
    )
  )
)

echo.
if "!OK!"=="0" (
  echo Chromium mirrors failed. This is OK.
  echo run.bat opens Microsoft Edge instead.
) else (
  echo Browser files are ready. run.bat still opens Microsoft Edge.
)
echo.
echo ============================================
echo   Install finished.
echo   Next: double-click run.bat
echo ============================================
echo.
pause
endlocal
