@echo off
cd /d "%~dp0"
title Guokao Xingce v1 Launcher
if exist "C:\Users\wangyi\anaconda3\python.exe" (
    "C:\Users\wangyi\anaconda3\python.exe" "%~dp0scripts\serve.py"
    goto :eof
)
where python >nul 2>nul
if %errorlevel%==0 (
    python "%~dp0scripts\serve.py"
    goto :eof
)
explorer.exe "%~dp0web\index.html"
