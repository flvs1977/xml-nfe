@echo off
cd /d "%~dp0"
python nfe_to_excel.py
if errorlevel 1 pause
