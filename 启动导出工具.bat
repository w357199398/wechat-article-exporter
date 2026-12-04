@echo off
cd /d "%~dp0"
python -m pip install -q -r requirements.txt
start "Wechat2Word" /MIN python "wechat2word\app.py"
ping -n 4 127.0.0.1 >nul
start "" http://127.0.0.1:8765/
echo Tool started. Browser opened at http://127.0.0.1:8765/
echo Close the "Wechat2Word" window to stop the server.
pause
