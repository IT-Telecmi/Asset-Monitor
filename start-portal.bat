@echo off
cd /d "%~dp0"
where py >nul 2>nul
if %errorlevel%==0 (py -3 server.py --lan) else (python server.py --lan)
echo.
echo The portal stopped. If Python is missing, install it from python.org and tick "Add python.exe to PATH".
pause
