@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 即将安装 Python 依赖（pywin32 / Pillow / PyMuPDF）。
echo 注意：Word / Excel / PowerPoint 转换仍需要本机已安装 Microsoft Office。
set "REQ=%~dp0requirements.txt"
if not exist "%REQ%" set "REQ=%~dp0..\requirements.txt"
if not exist "%REQ%" (
    echo 未找到 requirements.txt。
    pause
    exit /b 1
)
set "PY="
where python >nul 2>nul && set "PY=python"
if not defined PY where py >nul 2>nul && set "PY=py -3"
if not defined PY (
    echo 未找到 Python。请先安装 Python 3.10+（安装时勾选 Add Python to PATH）。
    pause
    exit /b 1
)
%PY% -m pip install -r "%REQ%"
echo.
echo 依赖安装结束。之后可双击 启动.bat 启动。
pause
