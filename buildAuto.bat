@echo off
echo ============================================
echo Building Attendance System
echo ============================================

echo.
echo Step 1: Cleaning old builds...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
if exist *.spec del *.spec

echo.
echo Step 2: Installing required packages...
python -m pip install --upgrade pip setuptools wheel
python -m pip install pyinstaller==6.0.0
python -m pip install pandas openpyxl xlrd

echo.
echo Step 3: Building executable with safe options...
python -m PyInstaller ^
    --onefile ^
    --windowed ^
    --name AttendanceSystem ^
    --no-upx ^
    --clean ^
    --hidden-import pandas ^
    --hidden-import openpyxl ^
    --hidden-import xlrd ^
    --hidden-import numpy ^
    --collect-all pandas ^
    --collect-all openpyxl ^
    attendance_app.py

echo.
echo ============================================
echo Build Complete! Check dist folder.
echo ============================================
pause