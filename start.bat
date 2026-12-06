@echo off
chcp 65001 >nul
cd /d "%~dp0"
title DocForge Studio — Ekstraktor Manuali AI

if not exist ".venv\Scripts\python.exe" (
    echo [1/2] Tworzenie srodowiska Python...
    if exist "%LOCALAPPDATA%\Programs\Python\Python314\python.exe" (
        "%LOCALAPPDATA%\Programs\Python\Python314\python.exe" -m venv .venv
    ) else (
        py -3 -m venv .venv
    )
    echo [2/2] Instalacja bibliotek...
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
)

echo ========================================================
echo   DocForge Studio uruchamia sie na: http://127.0.0.1:8000
echo   Zamknij to okno, aby wylaczyc aplikacje.
echo ========================================================

start "" "http://127.0.0.1:8000"
".venv\Scripts\python.exe" server.py
pause
