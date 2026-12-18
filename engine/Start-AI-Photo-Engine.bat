@echo off
REM ============================================================
REM  AI Photo Finder - Instant Search Engine - double-click me
REM  Keep this window open while colleagues use instant search.
REM ============================================================
cd /d "%~dp0"
title AI Photo Finder - Instant Search Engine
echo.
echo  AI Photo Finder - Instant Search Engine
echo  ---------------------------------------
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY where python >nul 2>nul && set "PY=python"
if not defined PY goto nopython

if exist ".venv\Scripts\python.exe" goto haveenv
echo  [1/4] Creating a private Python environment ...
%PY% -m venv .venv
:haveenv
set "VPY=.venv\Scripts\python.exe"

echo  [2/4] Installing / checking components - the first run takes a few minutes ...
"%VPY%" -m pip install --disable-pip-version-check -q --upgrade pip >nul 2>nul
"%VPY%" -m pip install --disable-pip-version-check -q -r requirements.txt
if errorlevel 1 goto noinstall
REM Optional speed-ups, skipped silently when not available for this Python version.
"%VPY%" -m pip install --disable-pip-version-check -q onnxruntime >nul 2>nul
"%VPY%" -m pip install --disable-pip-version-check -q pillow-heif onnx >nul 2>nul

if exist "cloudflared.exe" goto havetunnel
echo  [3/4] Downloading the free Cloudflare public-link tool ...
powershell -NoProfile -ExecutionPolicy Bypass -Command "Invoke-WebRequest -UseBasicParsing https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-amd64.exe -OutFile cloudflared.exe"
:havetunnel

echo  [4/4] Starting. The first start downloads the face model, about 260 MB,
echo        then indexes all event photos once - about 15 to 40 minutes.
echo        Colleagues can search as soon as photos are indexed.
echo.
"%VPY%" server.py
echo.
echo  The engine stopped. Press any key to close this window.
pause >nul
exit /b 0

:nopython
echo  Python is not installed. Install it from https://www.python.org/downloads/ and run this again.
pause
exit /b 1

:noinstall
echo  Could not install the required components. Check the internet connection and run this again.
pause
exit /b 1
