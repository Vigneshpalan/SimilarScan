@echo off
title SimilarScan -- Build EXE
color 0A

echo Checking for Python...
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo Python not found. Installing Python 3.11...

    set "PYTHON_URL=https://www.python.org/ftp/python/3.11.9/python-3.11.9-amd64.exe"
    set "PYTHON_INSTALLER=%TEMP%\python_installer.exe"

    echo Downloading Python...
    powershell -Command "Invoke-WebRequest -Uri '%PYTHON_URL%' -OutFile '%PYTHON_INSTALLER%'"

    echo Installing Python...
    "%PYTHON_INSTALLER%" /quiet InstallAllUsers=1 PrependPath=1 Include_test=0

    echo Waiting for install to complete...
    timeout /t 10 /nobreak >nul

    echo Cleaning up installer...
    del "%PYTHON_INSTALLER%"

    echo Python installation completed. Please restart this script.
    pause
    exit /b
)

echo.
echo Python detected.
python --version

echo.
echo Installing required packages...
python -m pip install --upgrade pip --quiet
python -m pip install customtkinter pandas rapidfuzz openpyxl xlrd pyinstaller --quiet

echo.
echo Building EXE...
python -m PyInstaller --onefile --windowed ^
    --name "SimilarScan" ^
    --hidden-import customtkinter ^
    --hidden-import pandas ^
    --hidden-import rapidfuzz ^
    --hidden-import openpyxl ^
    --hidden-import xlrd ^
    --collect-all customtkinter ^
    similarscan.py

echo.
echo Done! Your EXE is in the dist\ folder.
pause