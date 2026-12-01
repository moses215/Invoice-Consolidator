@echo off
rem Starts the Invoice Consolidator with the local helper (needed for FDA product codes).
cd /d "%~dp0"
set "PY=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
if not exist "%PY%" set "PY=python"
title Invoice Consolidator
"%PY%" server.py
if errorlevel 1 pause
