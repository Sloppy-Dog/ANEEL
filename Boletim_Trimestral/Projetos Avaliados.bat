@echo off
chcp 65001 >nul
cd /d "%~dp0"
python --version >nul 2>&1 || (
  echo Python nao encontrado. Instale o Python 3.9 ou superior em https://www.python.org
  echo e marque a opcao "Add Python to PATH" durante a instalacao.
  pause
  exit /b 1
)
python -c "import pandas, openpyxl, pdfplumber" 2>nul || (
  echo Instalando as bibliotecas necessarias ^(requirements.txt^)...
  python -m pip install -r requirements.txt
)
python Interface_Avaliados.py
if errorlevel 1 pause
