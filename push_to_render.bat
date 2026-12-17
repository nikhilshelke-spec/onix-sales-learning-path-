@echo off
title Push Updates to GitHub and Render
color 0b
echo ========================================================
echo   Pushing Onix Sales Learning Path to GitHub & Render
echo ========================================================
echo.
cd /d "%~dp0"

"C:\Users\nikhil.shelke\AppData\Local\Programs\Git\cmd\git.exe" add .
"C:\Users\nikhil.shelke\AppData\Local\Programs\Git\cmd\git.exe" commit -m "Update Onix Sales Learning Path"
"C:\Users\nikhil.shelke\AppData\Local\Programs\Git\cmd\git.exe" push origin main

echo.
echo ========================================================
echo If you see "main -> main", Render auto-deploy has started!
echo ========================================================
echo.
pause
