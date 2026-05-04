@echo off
cd /d "%~dp0"
python launcher_mobile.py
if errorlevel 1 py -3 launcher_mobile.py
