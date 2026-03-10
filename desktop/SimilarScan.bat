@echo off
title SimilarScan
color 0A

:: Check if packages already installed — skip if so
python -c "import customtkinter, pandas, rapidfuzz, openpyxl" >nul 2>&1
if errorlevel 1 (
    echo Installing required packages (first time only)...
    pip install customtkinter pandas rapidfuzz openpyxl xlrd --quiet
)

:: Launch the app
python similarscan.py
