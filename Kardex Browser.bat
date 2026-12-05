@echo off
REM Double-click to open the Kardex Browser (Windows).
cd /d "%~dp0"
where py >nul 2>nul && (py -3 kardex_browser.py & goto :eof)
where python >nul 2>nul && (python kardex_browser.py & goto :eof)
echo Python 3 was not found. Install it from https://www.python.org/downloads/ (tick "Add Python to PATH").
pause
