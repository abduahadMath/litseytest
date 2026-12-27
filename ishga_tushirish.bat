@echo off
cd /d "%~dp0"
py -m pip install -q --disable-pip-version-check -r requirements.txt
py bot.py
pause
