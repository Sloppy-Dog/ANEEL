@echo off
chcp 65001 >nul
cd /d "%~dp0"
python Interface_Trimestre.py
if errorlevel 1 pause
