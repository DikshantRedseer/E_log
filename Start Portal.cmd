@echo off
title Cartway e-logistics portal
cd /d "%~dp0"
if not exist node_modules (
  echo Installing dependencies, first run only...
  call npm install --no-audit --no-fund
)
set VITE_AUTH_ENABLED=false
echo.
echo  Cartway portal is starting at http://127.0.0.1:5180/
echo  Keep this window open while you use the portal. Close it to stop.
echo.
start "" http://127.0.0.1:5180/
call node_modules\.bin\vite dev --host 127.0.0.1 --port 5180 --strictPort
