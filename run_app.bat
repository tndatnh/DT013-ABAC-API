@echo off
echo ===================================================
echo   Starting Damn Vulnerable RESTaurant API (PostgreSQL)
echo ===================================================
cd /d "%~dp0Damn-Vulnerable-RESTaurant-API-Game\app"
..\..\venv\Scripts\python.exe -m uvicorn main:app --host 127.0.0.1 --port 8091 --reload
pause
