@echo off
rem Builds dist\excel2pdf\excel2pdf.exe with PyInstaller.
rem Keep this file ASCII-only: cmd.exe on Korean Windows reads it as CP949.

setlocal
cd /d "%~dp0"
set APP_NAME=excel2pdf

echo [1/3] Installing packages...
python -m pip install -r requirements.txt
if errorlevel 1 (
    echo Package installation failed.
    exit /b 1
)

echo [2/3] Building...
python -m PyInstaller ^
    --name "%APP_NAME%" ^
    --onedir ^
    --windowed ^
    --clean ^
    --noconfirm ^
    --hidden-import win32com.client ^
    --hidden-import pywintypes ^
    --hidden-import pythoncom ^
    --collect-all tkinterdnd2 ^
    main.py
if errorlevel 1 (
    echo Build failed.
    exit /b 1
)

echo [3/3] Done: dist\%APP_NAME%\%APP_NAME%.exe
endlocal
