@echo off
title Cool Empire - Website and Excel Server
cd /d "%~dp0"
echo Starting Cool Empire server...
set OPEN_BROWSER=1
node server.js
if errorlevel 1 (
  echo.
  echo Could not start the server. Make sure Node.js is installed and npm install has been run.
  pause
)


