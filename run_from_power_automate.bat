@echo off
cd /d "%~dp0"
python sorter_launcher.py --from-power-automate
exit /b %errorlevel%
