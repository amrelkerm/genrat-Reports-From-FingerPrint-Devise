from cx_Freeze import Executable, setup

build_exe_options = {
    "packages": ["os", "sys", "tkinter", "pandas", "openpyxl", "numpy"],
    "include_files": [],
    "excludes": ["tkinter.test", "unittest"],
    "optimize": 2,
}

setup(
    name="AttendanceSystem",
    version="1.0",
    description="Attendance processing app",
    options={"build_exe": build_exe_options},
    executables=[Executable("attendance_app.py", base="Win32GUI")],
)
