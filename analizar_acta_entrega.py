"""
Script para analizar el ACTA DE ENTREGA Y RECEPCIÓN
"""
import sys
import glob
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

# Ruta al documento
archivo = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\SEGUNDA ETAPA\ENTREGA RIOSH\ACTA DE ENTREGA Y RECEPCIÓN CONFORME DEL REGLAMENTO INTERNO DE ORDEN.docx"

print("=" * 80)
print("ANALIZANDO ACTA DE ENTREGA Y RECEPCIÓN")
print("=" * 80)
print()

try:
    doc = Document(archivo)
    
    print("PRIMEROS PÁRRAFOS DEL DOCUMENTO:")
    print("=" * 80)
    
    for i, parrafo in enumerate(doc.paragraphs[:15], 1):
        if parrafo.text.strip():
            print(f"\nPárrafo {i}:")
            print(parrafo.text[:200])
    
    print("\n" + "=" * 80)
    print("BUSCANDO PÁRRAFO PROBLEMÁTICO:")
    print("=" * 80)
    
    for i, parrafo in enumerate(doc.paragraphs, 1):
        if 'se originó a raíz' in parrafo.text.lower() or 'con fecha por' in parrafo.text.lower():
            print(f"\nPárrafo {i} ENCONTRADO:")
            print(f"TEXTO COMPLETO: {parrafo.text}")
            print()

except Exception as e:
    print(f"ERROR: {e}")
    import traceback
    traceback.print_exc()

input("\nPresiona ENTER para salir...")
