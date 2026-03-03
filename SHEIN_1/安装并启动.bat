@echo off
chcp 65001 >nul
cd /d "%~dp0"
title SHEIN 模板工具 - 安装并启动

echo.
echo ========== SHEIN 批量上传模板工具 ==========
echo.

:: 1. 检测 Python（先试 py 再试 python，兼容不同安装方式）
set PYCMD=
py --version >nul 2>&1
if %errorlevel% equ 0 (
    set PYCMD=py -3
    goto :found_py
)
python --version >nul 2>&1
if %errorlevel% equ 0 (
    set PYCMD=python
    goto :found_py
)
goto :no_python

:found_py
echo [√] 已检测到 Python
%PYCMD% --version
echo.

:: 2. 安装依赖（用 python -m pip 更稳定）
echo 正在安装/检查依赖...
echo.
%PYCMD% -m pip install -r requirements.txt -q
if errorlevel 1 (
    echo [X] 依赖安装失败。请检查网络后重试，或在本文件夹打开「命令提示符」手动执行：
    echo     %PYCMD% -m pip install -r requirements.txt
    echo.
    echo 若仍失败，请打开「环境配置说明.txt」按步骤操作。
    pause
    exit /b 1
)
echo [√] 依赖已就绪
echo.

:: 3. 启动应用
echo 正在启动应用...
echo 浏览器将自动打开；若未打开，请手动访问：http://localhost:8501
echo 关闭浏览器或本窗口即可停止应用。
echo.
%PYCMD% -m streamlit run app.py
pause
exit /b 0

:no_python
echo [X] 未检测到 Python 或未加入系统 PATH
echo.
echo 请按下面步骤操作：
echo   1. 打开下方页面下载 Python（建议 3.10 或 3.11）
echo   2. 运行安装程序时，务必勾选 「Add python.exe to PATH」
echo   3. 安装完成后，关闭本窗口，重新双击「安装并启动.bat」
echo.
echo 若已安装 Python 仍提示未检测到，请打开「环境配置说明.txt」按步骤排查。
echo.
start https://www.python.org/downloads/
pause
exit /b 1
