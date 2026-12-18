@echo off
REM ============================================================
REM  AI Photo Finder - Instant Search Engine (double-click me)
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
if not defined PY (
  echo  Python is not installed. Install it from https://www.python.org/downloads/ and run this again.
  pause
  exit /b 1
)
if not exist ".venv\Scripts\python.exe" (
  echo  [1/4] Creating a private Python environment ...
  %PY% -m venv .venv
)
set "VPY=.venv\Scripts\python.exe"
echo  [2/4] Installing / checking components (first run takes a few minutes) ...
"%VPY%" -m pip install --disable-pip-version-check -q --upgrade pip >nul 2>nul
"%VPY%" -m pip install --disable-pip-version-check -q -r requirements.txt
if errorlevel 1 (
  echo  Could not install the required components. Check your internet connection and try again.
  pause
  exit /b 1
)
REM Optional speed-ups: skipped silently if not available for this Python version.
"%VPY%" -m pip install --disable-pip-version-check -q onnxruntime >nul 2>nul
"%VPY%" -m pip install --disable-pip-version-check -q pillow-heif onnx >nul 2>nul
if not exist "cloudflared.exe" (
  echo  [3/4] Downloading the secure public-link tool (Cloudflare) ...
  powershell -NoProfile -ExecutionPolicy Bypass -Command "Invoke-WebRequest -UseBasicParsing https://github.com/cloudflare/cloudflared/releases/latest/download/cloudflared-windows-amd64.exe -OutFile cloudflared.exe"
)
echo  [4/4] Starting. The first start downloads the face models (about 260 MB)
echo        and then indexes all event photos once - this can take 15-40 minutes.
echo        Colleagues can search as soon as photos are indexed.
echo.
"%VPY%" server.py
echo.
echo  The engine stopped. Close this window, or press a key to exit.
pause >nul
