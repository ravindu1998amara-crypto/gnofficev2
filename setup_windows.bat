@echo off
setlocal
cd /d "%~dp0"
echo GN Office Offline - Setup
where py >nul 2>nul
if errorlevel 1 goto no_python
py -3 -m venv .venv
if errorlevel 1 goto failed
call .venv\Scripts\activate.bat
python -m pip install --upgrade pip
if errorlevel 1 goto failed
python -m pip install -r requirements.txt
if errorlevel 1 goto failed
python -c "import app; print('Database initialized successfully')"
if errorlevel 1 goto failed
echo.
echo Setup complete. Run run_gn_offline.bat next.
pause
exit /b 0
:no_python
echo Python Launcher py was not found. Install Python 3.11+ and enable the Python Launcher.
pause
exit /b 1
:failed
echo Setup failed. Read the error above. Initial package installation requires internet.
pause
exit /b 1
