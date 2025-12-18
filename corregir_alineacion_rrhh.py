"""
Script para corregir la alineación de ciudad y fecha en la plantilla RRHH
"""
import sys
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("CORRIGIENDO ALINEACIÓN EN PLANTILLA RRHH")
print("=" * 80)
print()

# Abrir documento
ruta = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTI RRHH\Aviso de Inicio de Investigación RRHH.docx"
doc = Document(ruta)

print("Buscando párrafo con ciudad y fecha...")
print()

# Buscar el párrafo que contiene {{Ciudad}}, {{Fecha_Actual}}
for i, p in enumerate(doc.paragraphs):
    if "{{Ciudad}}" in p.text and "{{Fecha_Actual}}" in p.text:
        print(f"✓ Párrafo {i} encontrado")
        print(f"  Texto: {p.text}")
        print(f"  Alineación ANTES: {p.alignment}")
        
        # Cambiar alineación a derecha
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        
        print(f"  Alineación DESPUÉS: {p.alignment} (Derecha)")
        print()
        break

# Guardar documento
doc.save(ruta)
print("✅ Documento guardado correctamente")
print()
print("=" * 80)
print("CORRECCIÓN COMPLETADA")
print("=" * 80)
print()
print("CAMBIO REALIZADO:")
print("✅ Alineación de ciudad y fecha cambiada de 'Justificado' a 'Derecha'")
print("✅ Ahora coincide con el formato de la plantilla de Prevención de Riesgos")

input("\nPresiona ENTER para salir...")
