@echo off
chcp 65001 >nul
cd /d "%~dp0"
set PY=python
where python >nul 2>nul || set PY=py
echo [1/2] Sangуудыг суулгаж байна...
%PY% -m pip install -r requirements.txt
if errorlevel 1 (
  echo Suulgah uyd aldaa garlaa. Python suulgasan esehee shalgana uu.
  pause
  exit /b 1
)
echo [2/2] Server ajillaj ehelj baina...
start "" http://127.0.0.1:8000
echo Demo login: admin / admin123 (change the password before real deployment)
%PY% -m uvicorn main:app --port 8000
pause
