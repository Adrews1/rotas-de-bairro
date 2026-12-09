@echo off
cd /d "%~dp0"
where py >nul 2>nul
if errorlevel 1 (
 echo Instale Python 3 para Windows com o inicializador py e abra este arquivo novamente.
 pause
 exit /b 1
)
if not exist .venv\Scripts\python.exe py -3 -m venv .venv
.venv\Scripts\python -c "import openpyxl" 2>nul || .venv\Scripts\python -m pip install -r requirements.txt
.venv\Scripts\python app.py
pause
