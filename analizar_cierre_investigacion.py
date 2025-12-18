"""
Script para analizar el documento de cierre de investigación
"""
import sys
import glob
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

# Ruta al documento
archivo = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\SEGUNDA ETAPA\CIERRE DE INVESTIGACION\COMUNICACION CIERRE INVESTIGACION.docx"

print("=" * 80)
print("ANALIZANDO DOCUMENTO DE CIERRE DE INVESTIGACIÓN")
print("=" * 80)
print()

try:
    doc = Document(archivo)
    
    print("PRIMEROS PÁRRAFOS DEL DOCUMENTO:")
    print("=" * 80)
    
    for i, parrafo in enumerate(doc.paragraphs[:12], 1):
        if parrafo.text.strip():
            print(f"\nPárrafo {i}:")
            print(parrafo.text)
    
    print("\n" + "=" * 80)
    print("BUSCANDO PÁRRAFO CON 'con fecha por':")
    print("=" * 80)
    
    for i, parrafo in enumerate(doc.paragraphs, 1):
        if 'con fecha por' in parrafo.text.lower() or 'se originó a raíz' in parrafo.text.lower():
            print(f"\nPárrafo {i} ENCONTRADO:")
            print(parrafo.text)
            print()

except Exception as e:
    print(f"ERROR: {e}")
    import traceback
    traceback.print_exc()

input("\nPresiona ENTER para salir...")
