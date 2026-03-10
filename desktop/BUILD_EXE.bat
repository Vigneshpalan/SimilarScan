@echo off
title SimilarScan — Build EXE
color 0A

echo Installing packages...
pip install customtkinter pandas rapidfuzz openpyxl xlrd pyinstaller --quiet

echo Building EXE...
pyinstaller --onefile --windowed ^
  --name "SimilarScan" ^
  --hidden-import customtkinter ^
  --hidden-import pandas ^
  --hidden-import rapidfuzz ^
  --hidden-import openpyxl ^
  --hidden-import xlrd ^
  --collect-all customtkinter ^
  similarscan.py

echo.
echo Done! Find your EXE in the dist\ folder.
pause
