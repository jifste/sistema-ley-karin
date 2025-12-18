"""
Script para buscar el pie de firma completo en la plantilla telemática
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("BUSCANDO PIE DE FIRMA EN PLANTILLA TELEMÁTICA")
print("=" * 80)
print()

ruta_telematica = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIANTE\NOTIFICACION INICIO MAS CITACION TELEMATICA DENUNCIANTE.docx"

doc = Document(ruta_telematica)

print(f"Total de párrafos: {len(doc.paragraphs)}")
print()

# Mostrar TODOS los párrafos
print("TODOS LOS PÁRRAFOS:")
print("-" * 80)
for i, p in enumerate(doc.paragraphs):
    texto = p.text.strip()
    if texto:
        print(f"Párrafo {i}: {texto[:100]}")
    else:
        print(f"Párrafo {i}: [VACÍO]")

print()
print("=" * 80)

# Buscar específicamente nombres o RUT que puedan indicar firma
print()
print("BUSCANDO DATOS DE FIRMA:")
print("-" * 80)
for i, p in enumerate(doc.paragraphs):
    texto = p.text
    if any(keyword in texto for keyword in ["José", "Fernández", "18.643", "Comisión", "Investigador"]):
        print(f"Párrafo {i}: {texto}")

input("\nPresiona ENTER para salir...")
