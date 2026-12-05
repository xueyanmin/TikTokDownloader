@echo off
chcp 65001 >nul
setlocal
set "PROJECT_ROOT=%~dp0"
set "PROJECT_PYTHON=%PROJECT_ROOT%.runtime\python312\python.exe"

if not exist "%PROJECT_PYTHON%" (
    echo 未找到项目自带的 Python 运行环境：
    echo %PROJECT_PYTHON%
    echo 请确认压缩包已经完整解压后再启动。
    pause
    exit /b 1
)

pushd "%PROJECT_ROOT%"
"%PROJECT_PYTHON%" main.py
set "PROGRAM_EXIT_CODE=%ERRORLEVEL%"
popd

if not "%PROGRAM_EXIT_CODE%"=="0" (
    echo.
    echo 原终端程序启动或运行失败，退出代码：%PROGRAM_EXIT_CODE%
    pause
)
exit /b %PROGRAM_EXIT_CODE%
