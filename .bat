
@echo off
title Smart Research Paper Formatter

echo Installing required packages...
py -m pip install -r requirements.txt

if errorlevel 1 (
    echo Installation failed!
    pause
    exit /b 1
)

echo Starting Smart Research Paper Formatter...
py main.py

pause
