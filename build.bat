@echo off
echo Building Teams Reminder Creator...
pyinstaller --onefile --windowed --name "TeamsReminder" --icon "icon.ico" reminder_app.py
echo.
echo Done! Find TeamsReminder.exe in the dist\ folder.
pause
