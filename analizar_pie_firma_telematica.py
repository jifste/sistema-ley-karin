"""
Script para analizar el pie de firma de la plantilla telemática
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("ANALIZANDO PIE DE FIRMA DE PLANTILLA TELEMÁTICA")
print("=" * 80)
print()

ruta_telematica = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIANTE\NOTIFICACION INICIO MAS CITACION TELEMATICA DENUNCIANTE.docx"

doc = Document(ruta_telematica)

print(f"Total de párrafos: {len(doc.paragraphs)}")
print()

# Buscar "Saludos cordiales" y mostrar los párrafos siguientes
for i, p in enumerate(doc.paragraphs):
    if "Saludos cordiales" in p.text:
        print(f"✓ Encontrado 'Saludos cordiales' en párrafo {i}")
        print()
        print("Párrafos del pie de firma:")
        print("-" * 80)
        # Mostrar desde "Saludos cordiales" hasta el final
        for j in range(i, len(doc.paragraphs)):
            texto = doc.paragraphs[j].text
            print(f"Párrafo {j}: {texto}")
        break

input("\nPresiona ENTER para salir...")
