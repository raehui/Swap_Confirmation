@echo off
chcp 65001 >nul
cd /d "%~dp0"
python pdf_to_excel.py %*
pause
