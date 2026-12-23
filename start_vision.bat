@echo off
cd /d C:\Users\Haiyan\vision
timeout /t 15 /nobreak
call venv\Scripts\activate.bat
python vision.py
pause
