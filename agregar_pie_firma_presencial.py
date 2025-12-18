"""
Script para agregar pie de firma a la plantilla presencial
"""
import sys
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("AGREGANDO PIE DE FIRMA A NOTIFICACIÓN PRESENCIAL")
print("=" * 80)
print()

ruta = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIANTE\NOTIFICACION INICIO MAS CITACION PRESENCIAL DENUNCIANTE.docx"

doc = Document(ruta)

print(f"Total de párrafos ANTES: {len(doc.paragraphs)}")
print()

# Buscar "Saludos cordiales"
indice_saludos = None
for i, p in enumerate(doc.paragraphs):
    if "Saludos cordiales" in p.text:
        indice_saludos = i
        print(f"✓ Encontrado 'Saludos cordiales' en párrafo {i}")
        break

if indice_saludos is None:
    print("❌ No se encontró 'Saludos cordiales'")
    input("\nPresiona ENTER para salir...")
    sys.exit(1)

# Agregar párrafos vacíos y el pie de firma
print()
print("Agregando pie de firma:")
print("-" * 80)

# Agregar 3 párrafos vacíos para espacio
for _ in range(3):
    doc.add_paragraph()

# Agregar nombre del investigador (centrado)
p_nombre = doc.add_paragraph("{{Nombre_Investigador_1}}")
p_nombre.alignment = WD_ALIGN_PARAGRAPH.CENTER
print("✓ Agregado: {{Nombre_Investigador_1}}")

# Agregar RUT (centrado)
p_rut = doc.add_paragraph("{{RUT_Investigador_1}}")
p_rut.alignment = WD_ALIGN_PARAGRAPH.CENTER
print("✓ Agregado: {{RUT_Investigador_1}}")

# Agregar cargo (centrado)
p_cargo = doc.add_paragraph("Comisión Investigadora")
p_cargo.alignment = WD_ALIGN_PARAGRAPH.CENTER
print("✓ Agregado: Comisión Investigadora")

# Guardar el documento
doc.save(ruta)

print()
print(f"Total de párrafos DESPUÉS: {len(doc.paragraphs)}")
print()

print("=" * 80)
print("PIE DE FIRMA AGREGADO CORRECTAMENTE")
print("=" * 80)

input("\nPresiona ENTER para salir...")
