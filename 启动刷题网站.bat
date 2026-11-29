@echo off
cd /d "%~dp0"
title Guokao Xingce v1 Launcher
where python >nul 2>nul
if %errorlevel%==0 (
    python "%~dp0scripts\serve.py"
    goto :eof
)
where py >nul 2>nul
if %errorlevel%==0 (
    py "%~dp0scripts\serve.py"
    goto :eof
)
if exist "%USERPROFILE%\anaconda3\python.exe" (
    "%USERPROFILE%\anaconda3\python.exe" "%~dp0scripts\serve.py"
    goto :eof
)
if exist "%USERPROFILE%\miniconda3\python.exe" (
    "%USERPROFILE%\miniconda3\python.exe" "%~dp0scripts\serve.py"
    goto :eof
)
explorer.exe "%~dp0web\index.html"
