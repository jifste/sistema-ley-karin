"""
Script para leer y analizar la plantilla de AMONESTACIÓN
"""
import sys
import glob
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

# Buscar el archivo
patron = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\SEGUNDA ETAPA\AMONESTACION\*.docx"
archivos = glob.glob(patron)

print("=" * 80)
print("ANALIZANDO PLANTILLA DE AMONESTACIÓN")
print("=" * 80)
print()

# Usar el archivo principal (no BACKUP)
plantilla = None
for archivo in archivos:
    if "BACKUP" not in archivo:
        plantilla = archivo
        break

if not plantilla:
    print("ERROR: No se encontró la plantilla")
    input("\nPresiona ENTER para salir...")
    sys.exit(1)

print(f"Archivo: {plantilla.split(chr(92))[-1]}")
print()

try:
    doc = Document(plantilla)
    
    print("PRIMEROS PÁRRAFOS DEL DOCUMENTO:")
    print("=" * 80)
    
    for i, parrafo in enumerate(doc.paragraphs[:15], 1):
        if parrafo.text.strip():
            print(f"\nPárrafo {i}:")
            print(parrafo.text)
            
            # Buscar el párrafo con la individualización
            if 'funcionario' in parrafo.text.lower() or 'cédula de identidad' in parrafo.text.lower():
                print("\n>>> ESTE ES EL PÁRRAFO CON LA INDIVIDUALIZACIÓN <<<")

except Exception as e:
    print(f"ERROR: {e}")
    import traceback
    traceback.print_exc()

input("\nPresiona ENTER para salir...")
