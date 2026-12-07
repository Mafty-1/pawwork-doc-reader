@echo off
chcp 65001 >nul
cd /d "%~dp0"

rem 优先使用仓库自带的 .venv
set "PY=%~dp0..\.venv\Scripts\pythonw.exe"
if not exist "%PY%" set "PY="
if not defined PY (
  set "PY=pythonw"
  where pythonw >nul 2>&1 || set "PY=python.exe"
)

rem 已经在跑就直接开页面
call :probe
if not errorlevel 1 goto open

start "" "%PY%" "%~dp0reader_server.py"

rem 最多等 15 秒，端口起来再开浏览器
for /l %%i in (1,1,15) do (
  timeout /t 1 >nul
  call :probe
  if not errorlevel 1 goto open
)

echo.
echo  [打不开] 阅读器服务没有起来，8770 端口无响应。
echo.
echo  请检查：
echo    1) 杀毒软件是否拦截了 pythonw.exe
echo    2) 8770 端口是否被占用：netstat -ano ^| find "8770"
echo    3) 日志：%~dp0运行日志.txt
echo.
echo  若开着代理（梯子）且把 127.0.0.1 也代理了，请在代理软件里把
echo  127.0.0.1 与 localhost 设为直连，或暂时关掉 TUN / 全局模式。
echo.
pause
exit /b 1

:open
start "" "http://127.0.0.1:8770/"
exit /b 0

:probe
netstat -an | find "127.0.0.1:8770" | find "LISTENING" >nul 2>&1
exit /b %errorlevel%