@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Installing dependencies if needed...
python -m pip install -q -r requirements.txt
echo Starting hotkey helper in background (tray icon, no console)...
start "" /MIN wscript "后台启动-快捷键助手.vbs"
echo Started. Look for the blue "W" tray icon.
echo Copy an article link, then press the Word hotkey (Ctrl+Alt+E) or TXT hotkey (Ctrl+Alt+T).
echo Right-click the tray icon to open output folder, view log, or exit.
timeout /t 3 >nul
