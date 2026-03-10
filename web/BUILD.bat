@echo off
title SimilarScan - Build EXE
color 0A

echo ============================================
echo   SimilarScan - Building Windows EXE
echo ============================================
echo.

:: Check Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python not found. Download from https://python.org
    pause
    exit /b
)

echo [1/4] Installing required packages...
pip install streamlit pandas rapidfuzz openpyxl xlrd pyinstaller --quiet
if errorlevel 1 (
    echo [ERROR] Failed to install packages.
    pause
    exit /b
)

echo [2/4] Packages installed OK
echo.
echo [3/4] Building EXE (this takes 2-5 minutes, please wait)...
pyinstaller similarscan.spec --noconfirm

if errorlevel 1 (
    echo.
    echo [ERROR] Build failed. See error above.
    pause
    exit /b
)

echo.
echo [4/4] Done!
echo ============================================
echo   Your EXE is ready:
echo   dist\SimilarScan.exe
echo ============================================
echo.
echo Double-click SimilarScan.exe to launch the app.
echo It will open automatically in your browser.
echo.
pause
