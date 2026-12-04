@echo off
REM Run this ONCE (and again after any update). It only installs what requirements.txt lists.
cd /d "%~dp0"
echo Installing Sorter Bot requirements for this Python:
python --version
echo.
python -m pip install -r requirements.txt
if errorlevel 1 (
  echo.
  echo Install failed. If your company blocks pip, ask IT to approve the packages in requirements.txt.
  pause
  exit /b 1
)
echo.
echo Done. Now double-click run_sorter.bat
pause
