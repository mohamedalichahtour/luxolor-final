@echo off
cd /d "%~dp0"
python --version >nul 2>&1
if errorlevel 1 (
    powershell -Command "Invoke-WebRequest -Uri https://www.python.org/ftp/python/3.10.11/python-3.10.11-amd64.exe -OutFile python_setup.exe"
    python_setup.exe /quiet InstallAllUsers=0 PrependPath=1
    timeout /t 60 /nobreak >nul
    del python_setup.exe
)
python -m pip install --upgrade pip --quiet
python -m pip install eel pandas openpyxl selenium==4.9.0 pydrive2 oauth2client google-api-python-client google-auth google-auth-oauthlib google-auth-httplib2 gevent gevent-websocket whichcraft numpy psutil --quiet
start /min pythonw.exe main.py
