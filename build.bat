@echo off
rem Build a standalone .exe with PyInstaller (run from this folder).
chcp 65001 >nul
echo Installing PyInstaller (requires network on first run)...
python -m pip install pyinstaller
echo Building...
pyinstaller --noconsole --onefile --name "便利贴" --icon "app_icon.ico" --add-data "reminder_character.png;." sticky_note.py
echo.
echo Done! The exe is in the "dist" folder.
pause
