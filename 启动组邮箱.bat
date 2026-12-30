@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 正在启动 Outlook 组邮箱工具...
python run.py
if errorlevel 1 (
  echo.
  echo python 启动失败，尝试使用 Python Launcher (py -3)...
  py -3 run.py
)
if errorlevel 1 if exist "D:\APP\Anaconda\2025.06\python.exe" (
  echo.
  echo py -3 启动失败，尝试使用本机 Anaconda Python...
  "D:\APP\Anaconda\2025.06\python.exe" run.py
)
pause
