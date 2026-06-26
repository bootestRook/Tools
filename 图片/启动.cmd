@echo off
setlocal
cd /d "%~dp0"

set "PYTHON=python"
where python >nul 2>nul
if errorlevel 1 set "PYTHON=py"
where %PYTHON% >nul 2>nul
if errorlevel 1 (
  echo Python not found. Install Python first.
  pause
  exit /b 1
)

where npm >nul 2>nul
if errorlevel 1 (
  echo npm not found. Install Node.js first.
  pause
  exit /b 1
)

%PYTHON% -m pip install -r requirements.txt
if errorlevel 1 (
  echo Python dependency install failed.
  pause
  exit /b 1
)

if not exist node_modules (
  npm install
  if errorlevel 1 (
    echo npm dependency install failed.
    pause
    exit /b 1
  )
)

npm run dev
