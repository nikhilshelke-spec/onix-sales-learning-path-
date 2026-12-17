@echo off
cd /d "%~dp0"
echo =========================================================================
echo   ONIX SALES NEW JOINER TRAINING PROGRAM (101 / 201 / 301)
echo =========================================================================
echo.
echo Starting Local Server on http://127.0.0.1:4000 ...
echo   Associate URL : http://127.0.0.1:4000/
echo   Admin URL     : http://127.0.0.1:4000/admin
echo.
timeout /t 2 /nobreak >nul
start http://127.0.0.1:4000/admin
"C:\Users\nikhil.shelke\AppData\Local\Programs\Python\Python311\python.exe" app.py
pause
