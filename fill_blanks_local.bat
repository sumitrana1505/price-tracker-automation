@echo off
rem ==========================================================================
rem  Fill today's blank rows from THIS PC
rem  When Flipkart refuses GitHub's servers (HTTP 429 on every product), the
rem  cloud runs leave the Flipkart rows of today's block blank. Flipkart does
rem  not block an Indian home/office connection, so this fetches ONLY the rows
rem  whose Price is still blank today - in "Competitor price monitoring" and
rem  "Secondary_Competitor" - and writes them into the Google Sheet. Every
rem  other cell is left exactly as it is.
rem
rem  Needs, in this folder (both are git-ignored, never committed):
rem    service_account.json  - the same Google service account key that is in
rem                            the GDRIVE_SERVICE_ACCOUNT_JSON GitHub secret
rem    sheet_id.txt          - the Google Sheet ID (one line)
rem
rem  Optional: fill_blanks_local.bat secondary   -> only Secondary_Competitor
rem            fill_blanks_local.bat primary     -> only Competitor price monitoring
rem ==========================================================================
title Fill blank price rows
chcp 65001 >nul
setlocal
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8

if not exist "service_account.json" (
    echo [ERROR] service_account.json is missing in %~dp0
    echo         Put the Google service account key file here ^(the same JSON as the
    echo         GDRIVE_SERVICE_ACCOUNT_JSON GitHub secret^) and run this again.
    pause
    exit /b 1
)
if not exist "sheet_id.txt" (
    echo [ERROR] sheet_id.txt is missing in %~dp0
    echo         Create it with the Google Sheet ID on one line and run this again.
    pause
    exit /b 1
)

set "PY=python"
if exist "%~dp0..\.venv\Scripts\python.exe" set "PY=%~dp0..\.venv\Scripts\python.exe"
if exist "%~dp0.venv\Scripts\python.exe" set "PY=%~dp0.venv\Scripts\python.exe"

set "WHICH=%~1"
if "%WHICH%"=="" set "WHICH=all"

echo Filling today's blank rows (%WHICH%) from this PC...
"%PY%" price_tracker_engine.py --only-missing --sheet %WHICH%
set RC=%ERRORLEVEL%

echo.
if %RC% neq 0 (echo Finished with errors - see above.) else (echo Done.)
if /i not "%~2"=="nopause" pause
exit /b %RC%
