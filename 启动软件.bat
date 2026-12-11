@echo off
chcp 65001 >nul
setlocal
set PY=C:\Users\82235\AppData\Local\Programs\Python\Python313\python.exe
if not exist "%PY%" set PY=python
cd /d "%~dp0"
"%PY%" main.py
if errorlevel 1 pause
