@echo off
rem Build SlideTrace.exe on Windows. Result: dist\SlideTrace.exe
python -m pip install --upgrade pyinstaller PySide6
python -m PyInstaller --noconfirm --windowed --onefile --name SlideTrace run_gui.py
echo.
echo Done. The program is dist\SlideTrace.exe
pause
