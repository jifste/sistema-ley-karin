"""
Script para modificar la plantilla de Designación de Investigador (versión corregida)
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("MODIFICANDO PLANTILLA: DESIGNACIÓN DE INVESTIGADOR")
print("=" * 80)
print()

ruta = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\DESIGNACION INVESTIGADOR\DESIGNACIÓN DE INVESTIGADOR PARA PROCEDIMIENTO DE INVESTIGACIÓN INTERNA.docx"

doc = Document(ruta)

print(f"Total de párrafos ANTES: {len(doc.paragraphs)}")
print()

# Modificar los párrafos 6, 7 y 8
# Párrafo 6 - Investigador 1
print(f"✓ Párrafo 6 - Investigador 1")
print(f"  ANTES: {repr(doc.paragraphs[6].text)}")
doc.paragraphs[6].text = "Nombre completo: {{Nombre_Investigador_1}}\nRUT: {{RUT_Investigador_1}}\n"
print(f"  DESPUÉS: {repr(doc.paragraphs[6].text)}")
print()

# Párrafo 7 - Investigador 2
print(f"✓ Párrafo 7 - Investigador 2")
print(f"  ANTES: {repr(doc.paragraphs[7].text)}")
doc.paragraphs[7].text = "Nombre completo: {{Nombre_Investigador_2}}\nRUT: {{RUT_Investigador_2}}\n"
print(f"  DESPUÉS: {repr(doc.paragraphs[7].text)}")
print()

# Párrafo 8 - Investigador 3
print(f"✓ Párrafo 8 - Investigador 3")
print(f"  ANTES: {repr(doc.paragraphs[8].text)}")
doc.paragraphs[8].text = "Nombre completo: {{Nombre_Investigador_3}}\nRUT: {{RUT_Investigador_3}}\n"
print(f"  DESPUÉS: {repr(doc.paragraphs[8].text)}")
print()

# Guardar el documento
doc.save(ruta)

print("✅ Plantilla modificada - 3 investigadores actualizados")
print()
print("=" * 80)
print("MODIFICACIÓN COMPLETADA")
print("=" * 80)

input("\nPresiona ENTER para salir...")
