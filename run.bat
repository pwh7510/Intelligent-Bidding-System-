@echo off
setlocal
cd /d "%~dp0"

set "PY_EXE="
if exist "D:\Python 37\python.exe" set "PY_EXE=D:\Python 37\python.exe"
if not defined PY_EXE set "PY_EXE=python"

echo 使用解释器: %PY_EXE%
echo.
echo [1/2] 安装依赖...
"%PY_EXE%" -m pip install --upgrade pip
"%PY_EXE%" -m pip install -r requirements.txt

echo.
echo [2/2] 启动投标助手...
"%PY_EXE%" main.py

endlocal
