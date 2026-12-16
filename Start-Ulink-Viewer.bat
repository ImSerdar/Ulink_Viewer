@echo off
title Ulink Viewer Launcher
cd /d "%~dp0"

set "PATH=%PATH%;C:\Program Files\nodejs;C:\msys64\ucrt64\bin"

where node >nul 2>nul
if %ERRORLEVEL% NEQ 0 (
  echo [Ulink Viewer] Node.js was not found on PATH. Please install Node.js from https://nodejs.org/
  pause
  exit /b 1
)

if not exist "node_modules\electron" (
  echo [Ulink Viewer] First-time setup: installing dependencies...
  call npm.cmd install
  if %ERRORLEVEL% NEQ 0 (
    echo [Ulink Viewer] npm.cmd install failed.
    pause
    exit /b 1
  )
)

echo [Ulink Viewer] Launching desktop workspace...
node scripts\launch-electron.js
if %ERRORLEVEL% NEQ 0 (
  echo.
  echo [Ulink Viewer] Exited with error code %ERRORLEVEL%.
  pause
)
