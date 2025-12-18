@echo off
title Generador Documentos Ley Karin

echo ==========================================
echo   GENERADOR DOCUMENTOS LEY KARIN
echo ==========================================
echo.

REM Instalar dependencias
pip install python-docx docx2pdf >nul 2>&1

REM Ejecutar generador
"C:\Users\Usuario\AppData\Local\Programs\Python\Python314\python.exe" generar_documentos.py

pause
