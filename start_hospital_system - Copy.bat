@echo off
title Hospital Management System
cd /d "%~dp0"
echo ========================================
echo    Hospital Management System
echo ========================================
echo.
''python app.py
flask run --host=0.0.0.0 --port=5000
if errorlevel 1 echo.
if errorlevel 1 echo Application stopped because of an error.
pause
