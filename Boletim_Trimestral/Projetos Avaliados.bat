@echo off
chcp 65001 >nul
cd /d "%~dp0"
python -c "import pdfplumber" 2>/dev/null || (
  echo Instalando a biblioteca pdfplumber, usada para ler os PDFs...
  python -m pip install pdfplumber
)
python Interface_Avaliados.py
if errorlevel 1 pause
