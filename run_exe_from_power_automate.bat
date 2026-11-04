@echo off
cd /d "%~dp0"
"Sorter Bot.exe" --from-power-automate
exit /b %errorlevel%
