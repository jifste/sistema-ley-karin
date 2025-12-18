"""
Script para buscar en todos los documentos de plantillas
"""
import sys
import os
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("BUSCANDO 'DENUNCIA PRESENTADA' EN TODAS LAS PLANTILLAS")
print("=" * 80)
print()

base_path = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas"

for root, dirs, files in os.walk(base_path):
    for file in files:
        if file.endswith('.docx') and not file.startswith('~$'):
            ruta = os.path.join(root, file)
            try:
                doc = Document(ruta)
                for i, p in enumerate(doc.paragraphs):
                    if "denuncia presentada" in p.text.lower() or "proceso se originó" in p.text.lower():
                        print(f"✓ ENCONTRADO EN: {file}")
                        print(f"  Ruta: {ruta}")
                        print(f"  Párrafo {i}: {p.text[:200]}...")
                        print()
                        break
            except Exception as e:
                pass

input("\nPresiona ENTER para salir...")
