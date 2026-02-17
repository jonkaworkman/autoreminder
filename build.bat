@echo off
echo Building AutoReminder...
pyinstaller --onefile --windowed --name "AutoReminder" --icon "icon.ico" --add-data "icon.ico;." reminder_app.py
echo.
echo Done! Find AutoReminder.exe in the dist\ folder.
pause
