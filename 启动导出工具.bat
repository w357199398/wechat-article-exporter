@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Installing dependencies if needed...
python -m pip install -q -r requirements.txt
echo Starting server in background (tray icon, no console)...
start "" /MIN wscript "后台启动-网页工具.vbs"
echo Started. Look for the blue "W" tray icon; the browser will open shortly.
echo Right-click the tray icon to open the page or exit.
timeout /t 3 >nul
