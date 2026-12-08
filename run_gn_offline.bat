@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" goto no_setup
powershell -NoProfile -Command "$c = Get-NetTCPConnection -LocalAddress 127.0.0.1 -LocalPort 5000 -State Listen -ErrorAction SilentlyContinue; if ($c) { exit 1 } else { exit 0 }"
if errorlevel 1 goto port_busy
start "GN Office Offline" http://127.0.0.1:5000/login
".venv\Scripts\python.exe" -m waitress --listen=127.0.0.1:5000 app:app
pause
exit /b 0
:no_setup
echo Setup has not been completed. Run setup_windows.bat first.
pause
exit /b 1
:port_busy
echo Port 5000 is already in use. Check which application is using it before continuing.
pause
exit /b 1
