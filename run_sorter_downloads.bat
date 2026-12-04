@echo off
REM Opens Sorter Bot pointed at your Downloads folder, scanning only files new since the last finalized sort.
REM Uses its own settings file (settings_downloads.json) so your normal Stomach setup is untouched.
cd /d "%~dp0"
python sorter_launcher.py --config settings_downloads.json
if errorlevel 1 pause
