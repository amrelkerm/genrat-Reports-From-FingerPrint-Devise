@echo off
echo Installing required packages...
pip install -r requirements.txt

echo Building executable...
pyinstaller --onefile --windowed --name AttendanceSystem attendance_app.py

echo Build complete!
pause