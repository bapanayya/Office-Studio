@echo off
setlocal
echo ========================================================
echo     Office Studio - Local Web Server Launcher
echo     Excel, Word & PowerPoint Offline Editor
echo ========================================================
echo.

cd /d "%~dp0"

echo Starting Office Studio Web App on http://localhost:8088...
start "" http://localhost:8088
node scripts\serve.js

pause
