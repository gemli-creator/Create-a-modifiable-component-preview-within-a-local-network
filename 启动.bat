@echo off
cd /d %~dp0
title ORNA Kit Manager

echo ============================================
echo   ORNA Kit Manager - Local Start
echo ============================================
echo.

REM 1. Detect Python
set PY=python
where python >nul 2>nul
if errorlevel 1 (
  where py >nul 2>nul
  if not errorlevel 1 ( set PY=py ) else (
    echo [ERROR] Python not found.
    echo Please install Python 3.11 from https://www.python.org/downloads/
    echo During install, CHECK "Add python.exe to PATH", then re-run this file.
    echo.
    pause
    exit /b
  )
)
echo [OK] Python command: %PY%
%PY% --version

REM 2. Install dependencies
echo.
echo Installing dependencies (first run needs internet, about 1-2 min)...
%PY% -m pip install -r requirements.txt
if errorlevel 1 (
  echo [WARN] Dependency install failed. Check your internet and retry.
  echo If dependencies were already installed before, you can ignore this.
  echo.
  pause
)

REM 3. Choose port (avoid occupied 5000)
set PORT=5000
powershell -Command "try{(New-Object System.Net.Sockets.TcpClient('127.0.0.1',5000)).Close();exit 0}catch{exit 1}" >nul 2>nul
if not errorlevel 1 (
  set PORT=5005
  echo [NOTE] Port 5000 is busy, using %PORT% instead.
)

REM 4. Wait for server then auto-open browser
start "" powershell -ExecutionPolicy Bypass -File open_browser.ps1 %PORT%

REM 5. Run server in foreground (keep this window open)
echo.
echo Starting server... browser will open at http://localhost:%PORT%
echo (If you see a RED error below, copy it and send to me)
echo.
%PY% app.py
echo.
echo [Server stopped] Press any key to close.
pause
