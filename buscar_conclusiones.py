"""
Script para buscar el documento de conclusiones de investigación
"""
import sys
import os
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

# Buscar en todas las carpetas de SEGUNDA ETAPA
base_path = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\SEGUNDA ETAPA"

print("=" * 80)
print("BUSCANDO DOCUMENTO DE CONCLUSIONES DE INVESTIGACIÓN")
print("=" * 80)
print()

for root, dirs, files in os.walk(base_path):
    for file in files:
        if file.endswith('.docx') and not file.startswith('~$'):
            ruta_completa = os.path.join(root, file)
            try:
                doc = Document(ruta_completa)
                
                # Buscar en los primeros párrafos si contiene "CONCLUSIONES DE INVESTIGACION"
                for parrafo in doc.paragraphs[:10]:
                    if 'CONCLUSIONES DE INVESTIGACION' in parrafo.text.upper():
                        print(f"ENCONTRADO: {file}")
                        print(f"Ruta: {ruta_completa}")
                        print()
                        
                        # Mostrar primeros párrafos
                        for i, p in enumerate(doc.paragraphs[:8], 1):
                            if p.text.strip():
                                print(f"Párrafo {i}: {p.text[:150]}")
                        
                        print()
                        break
            except:
                pass

input("\nPresiona ENTER para salir...")
