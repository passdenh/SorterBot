@echo off
cd /d "%~dp0"
python sorter_launcher.py
if errorlevel 1 pause
