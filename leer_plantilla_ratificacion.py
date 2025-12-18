"""
Script para leer la plantilla ACTA DE AUDIENCIA DE RATIFICACIÓN
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

plantilla = r"plantillas\SEGUNDA ETAPA\AUDIENCIA DENUNCIANTE\ACTA DE AUDIENCIA DE RATIFICACIÓN DE DENUNCIA Y OFRECIMIENTO DE PRUEBA.docx"

print("=" * 80)
print("LEYENDO: ACTA DE AUDIENCIA DE RATIFICACIÓN")
print("=" * 80)

try:
    doc = Document(plantilla)
    
    # Leer primeros 20 párrafos
    for i, parrafo in enumerate(doc.paragraphs[:20], 1):
        if parrafo.text.strip():
            print(f"\nPárrafo {i}:")
            print(parrafo.text)
    
except Exception as e:
    print(f"ERROR: {e}")

input("\nPresiona ENTER para salir...")
