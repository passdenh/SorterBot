@echo off
REM Run only with IT-approved Python / dependencies / PyInstaller.
cd /d "%~dp0"
python -m PyInstaller --noconfirm --clean --onefile --windowed --hidden-import=xlrd --hidden-import=pymupdf --name "Sorter Bot" sorter_launcher.py
if errorlevel 1 (
  echo Build failed. Confirm approved packages are installed.
  pause
  exit /b 1
)
copy /Y "dist\Sorter Bot.exe" "Sorter Bot.exe"
echo Build complete. Place settings.json and the Excel Brain beside the executable.
pause
