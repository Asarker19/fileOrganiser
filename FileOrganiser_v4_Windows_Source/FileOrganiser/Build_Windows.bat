@echo off
cd /d "%~dp0"
py -m pip install -r requirements.txt
if errorlevel 1 (echo Dependency installation failed. & pause & exit /b 1)
py -m PyInstaller --noconfirm --clean --onefile --windowed --name FileOrganiser FileOrganiser.py
if errorlevel 1 (echo Build failed. & pause & exit /b 1)
echo Build complete: dist\FileOrganiser.exe
pause
