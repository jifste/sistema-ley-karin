"""
Script para comparar y analizar los documentos de comunicación presencial vs telemática
"""
import sys
import glob
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

# Buscar archivos
patron_presencial = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIADO\*PRESENCIAL.docx"
patron_telematica = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIADO\*TELEMATICA.docx"

archivos_presencial = [a for a in glob.glob(patron_presencial) if "BACKUP" not in a]
archivos_telematica = [a for a in glob.glob(patron_telematica) if "BACKUP" not in a]

print("=" * 80)
print("COMPARANDO DOCUMENTOS DE COMUNICACIÓN")
print("=" * 80)
print()

# Analizar documento TELEMÁTICA (el que está bien)
print("DOCUMENTO TELEMÁTICA (CORRECTO):")
print("=" * 80)
for archivo in archivos_telematica:
    try:
        doc = Document(archivo)
        
        for i, parrafo in enumerate(doc.paragraphs, 1):
            texto = parrafo.text
            
            # Buscar el párrafo con los investigadores
            if 'fiscales investigadores' in texto.lower() or 'investigador' in texto.lower():
                print(f"\nPárrafo {i}:")
                print(texto)
                print()
    
    except Exception as e:
        print(f"ERROR: {e}")

print("\n" + "=" * 80)
print("DOCUMENTO PRESENCIAL (A CORREGIR):")
print("=" * 80)
for archivo in archivos_presencial:
    try:
        doc = Document(archivo)
        
        for i, parrafo in enumerate(doc.paragraphs, 1):
            texto = parrafo.text
            
            # Buscar el párrafo con los investigadores
            if 'fiscales investigadores' in texto.lower() or 'investigador' in texto.lower():
                print(f"\nPárrafo {i}:")
                print(texto)
                print()
    
    except Exception as e:
        print(f"ERROR: {e}")

input("\nPresiona ENTER para salir...")
