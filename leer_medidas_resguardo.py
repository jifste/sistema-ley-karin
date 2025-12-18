"""
Script para leer la plantilla de Adopción de Medidas de Resguardo
Versión 2 - usando ruta absoluta
"""
import sys
import os
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

# Usar ruta absoluta
base_path = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final"
plantilla = os.path.join(base_path, "plantillas", "PRIMERA ETAPA", "MEDIDAS DE RESGUARDO", "Adopción medidas de resguardo LEY KARIN.docx")

print("=" * 80)
print("LEYENDO: ADOPCIÓN DE MEDIDAS DE RESGUARDO")
print("=" * 80)
print(f"Ruta: {plantilla}")
print(f"Existe: {os.path.exists(plantilla)}")
print()

try:
    doc = Document(plantilla)
    
    # Leer primeros 10 párrafos
    for i, parrafo in enumerate(doc.paragraphs[:10], 1):
        if parrafo.text.strip():
            print(f"\nPárrafo {i}:")
            print(f"Texto: {parrafo.text[:200]}")
            
            # Verificar si tiene formato cursiva
            tiene_cursiva = False
            for run in parrafo.runs:
                if run.italic:
                    tiene_cursiva = True
                    print(f"  [RUN en cursiva: '{run.text[:50]}']")
            
            if tiene_cursiva:
                print("  ✓ Contiene texto en cursiva")
    
except Exception as e:
    print(f"ERROR: {e}")
    import traceback
    traceback.print_exc()

input("\nPresiona ENTER para salir...")
