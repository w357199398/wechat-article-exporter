@echo off
cd /d "%~dp0"
python -m pip install -q -r requirements.txt
echo Hotkey helper starting. Copy a WeChat article link, then press the Word hotkey (Ctrl+Alt+E by default) or TXT hotkey (Ctrl+Alt+T by default).
echo Output folder: see config.json (default: Desktop). Tray menu can edit it.
echo Minimize this window; right-click the tray icon to open output folder or exit.
python "wechat2word\hotkey_helper.py"
pause
