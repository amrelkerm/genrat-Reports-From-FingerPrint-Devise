@echo off
echo ============================================
echo Building Attendance System
echo ============================================

echo.
echo Step 1: Cleaning old builds...
if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
if exist output rmdir /s /q output
del *.spec 2>nul

echo.
echo Step 2: Installing dependencies...
python -m pip install --upgrade pip
python -m pip install pyinstaller pandas openpyxl xlrd

echo.
echo Step 3: Building executable...
python -m PyInstaller --onefile --windowed --name AttendanceSystem --hidden-import pandas --hidden-import openpyxl --hidden-import xlrd attendance_app.py

echo.
echo Step 4: Checking build result...
if exist "dist\AttendanceSystem.exe" (
    echo.
    echo ============================================
    echo ✅ BUILD SUCCESSFUL!
    echo ============================================
    echo.
    echo 📁 Your .exe is at: dist\AttendanceSystem.exe
    echo 📏 File size: 
    dir "dist\AttendanceSystem.exe" | find "AttendanceSystem"
    echo.
    echo You can now copy this file to any Windows 10 PC!
) else (
    echo.
    echo ❌ Build failed. Please check errors above.
)

echo.
pause