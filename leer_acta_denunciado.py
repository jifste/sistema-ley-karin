"""
Script para leer la plantilla ACTA DE AUDIENCIA DENUNCIADO (descargos)
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

plantilla = r"plantillas\SEGUNDA ETAPA\AUDIENCIA DENUNCIADO\ACTA DE AUDIENCIA DENUNCIADO.docx"

print("=" * 80)
print("LEYENDO: ACTA DE AUDIENCIA DENUNCIADO")
print("=" * 80)

try:
    doc = Document(plantilla)
    
    # Leer primeros 30 párrafos
    for i, parrafo in enumerate(doc.paragraphs[:30], 1):
        if parrafo.text.strip():
            print(f"\nPárrafo {i}:")
            print(parrafo.text)
    
except Exception as e:
    print(f"ERROR: {e}")

input("\nPresiona ENTER para salir...")
