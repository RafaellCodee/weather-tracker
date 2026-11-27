@echo off
cd /d "%~dp0"
start "" http://127.0.0.1:5050
"%USERPROFILE%\.local\bin\uv.exe" run app.py
