@echo off
setlocal enabledelayedexpansion
cd /d "%~dp0"
title NMPA Notice Scraper

echo ========================================
echo   NMPA Notice Scraper
echo ========================================
echo.

set "BOOTSTRAP="
where py >nul 2>nul
if %errorlevel% equ 0 (
    set "BOOTSTRAP=py -3"
    goto :BOOTSTRAP_READY
)

where python >nul 2>nul
if %errorlevel% equ 0 (
    set "BOOTSTRAP=python"
    goto :BOOTSTRAP_READY
)

echo [ERROR] Python was not found.
echo Please install Python 3.10+ and enable "Add Python to PATH".
goto :FAIL

:BOOTSTRAP_READY
if not defined RETRIED set "RETRIED=0"
if exist ".venv\Scripts\python.exe" (
    set "PY_CMD=.venv\Scripts\python.exe"
    goto :PY_READY
)

:CREATE_VENV
echo [1/4] Creating virtual environment .venv ...
%BOOTSTRAP% -m venv .venv
if errorlevel 1 (
    echo [ERROR] Failed to create virtual environment.
    goto :FAIL
)
set "PY_CMD=.venv\Scripts\python.exe"

:PY_READY
:INSTALL_DEPS
echo [2/4] Installing dependencies ...
"%PY_CMD%" -m pip install -r requirements.txt
if errorlevel 1 (
    if "%RETRIED%"=="0" (
        echo [WARN] Dependency install failed. Rebuilding .venv and retrying once ...
        set "RETRIED=1"
        rmdir /s /q ".venv"
        goto :CREATE_VENV
    )
    echo [ERROR] Failed to install dependencies.
    goto :FAIL
)

if not exist "output" mkdir output

echo.
set "MODE=1"
set /p MODE=Choose mode [1=incremental, 2=full, default=1]:
if "%MODE%"=="" set "MODE=1"

set "PAGES=1"
set /p PAGES=Enter page count [default=1]:
if "%PAGES%"=="" set "PAGES=1"

set "RUN_ARGS=--show-browser --max-pages %PAGES% --seen-urls-file output\seen_urls.txt --output-json output\nmpa_notices.json --output-csv output\nmpa_notices.csv --log-level INFO"

if "%MODE%"=="2" (
    set "RUN_ARGS=%RUN_ARGS% --full"
)

echo.
echo [3/4] Running scraper ...
echo Output folder: output\
echo.

"%PY_CMD%" nmpa_notice_scraper.py %RUN_ARGS%
if errorlevel 1 (
    echo.
    echo [ERROR] Scraper failed. Please check the logs above.
    goto :FAIL
)

echo.
echo [4/4] Done.
echo Result files:
echo   output\nmpa_notices.json
echo   output\nmpa_notices.csv
echo   output\seen_urls.txt
goto :END

:FAIL
echo.
echo The script did not finish successfully.

:END
echo.
pause
