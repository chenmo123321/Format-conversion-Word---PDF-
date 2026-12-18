@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "EXE="
if exist "%~dp0批量格式转换器.exe" set "EXE=%~dp0批量格式转换器.exe"
if not defined EXE if exist "%~dp0BatchConverter-v1.0.0-GUI.exe" set "EXE=%~dp0BatchConverter-v1.0.0-GUI.exe"
if defined EXE (
    if not exist "%~dp0runtime-temp" mkdir "%~dp0runtime-temp" >nul 2>nul
    if exist "%~dp0runtime-temp" set "TEMP=%~dp0runtime-temp"
    if exist "%~dp0runtime-temp" set "TMP=%~dp0runtime-temp"
    start "" "%EXE%" %*
    exit /b 0
)
set "APP=%~dp0app.py"
if not exist "%APP%" set "APP=%~dp0..\app.py"
if not exist "%APP%" (
    echo [提示] 未找到 批量格式转换器.exe，也未找到 app.py 源码。
    echo        请先运行 build_exe.py 打包，或在本目录保留源码后重试。
    pause
    exit /b 1
)
echo [提示] 未找到 批量格式转换器.exe，尝试用源码方式启动（需本机 Python 3.10+ 与依赖，见 README.md）。
set "PY="
where python >nul 2>nul && set "PY=python"
if not defined PY where py >nul 2>nul && set "PY=py -3"
if not defined PY (
    echo 未找到 Python。请先安装 Python 3.10+ 并运行 安装依赖.bat，或使用 Release 中的 exe。
    pause
    exit /b 1
)
%PY% "%APP%" %*
if errorlevel 1 pause
