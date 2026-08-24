@echo off
title SkillPulse - Alkhidmat Dashboard

cd /d "%~dp0"

IF NOT EXIST "venv" (
    echo [1/3] Virtual environment nahi mila, naya banaya ja raha hai...
    python -m venv venv
)

echo [2/3] Virtual environment activate karke libraries install ki ja rahi hain...
call venv\Scripts\activate.bat
venv\Scripts\python.exe -m pip install --upgrade pip
venv\Scripts\python.exe -m pip install -r requirements.txt

echo [3/3] SkillPulse Server start ho raha hai...
start "" http://127.0.0.1:5000

venv\Scripts\python.exe app.py
pause