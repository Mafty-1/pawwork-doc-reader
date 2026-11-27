@echo off
chcp 65001 >nul
cd /d "%~dp0"

set "PY=pythonw"
where pythonw >nul 2>&1 || set "PY=python.exe"

start "" %PY% "%~dp0reader_server.py"
timeout /t 2 >nul
start "" "http://127.0.0.1:8770/"
