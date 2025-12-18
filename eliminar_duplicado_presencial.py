"""
Script para eliminar contenido duplicado en notificación presencial
"""
import sys
from docx import Document
from docx.oxml import OxmlElement

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("ELIMINANDO CONTENIDO DUPLICADO EN NOTIFICACIÓN PRESENCIAL")
print("=" * 80)
print()

ruta = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIANTE\NOTIFICACION INICIO MAS CITACION PRESENCIAL DENUNCIANTE.docx"

doc = Document(ruta)

print(f"Total de párrafos ANTES: {len(doc.paragraphs)}")
print()

# Buscar el párrafo "Saludos cordiales" que marca el final del documento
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

# Contar cuántos párrafos hay después de "Saludos cordiales"
parrafos_despues = len(doc.paragraphs) - indice_saludos - 1
print(f"Párrafos después de 'Saludos cordiales': {parrafos_despues}")
print()

# Eliminar todos los párrafos después de "Saludos cordiales"
# Necesitamos eliminar desde el final hacia atrás para no afectar los índices
parrafos_eliminados = 0
for i in range(len(doc.paragraphs) - 1, indice_saludos, -1):
    p = doc.paragraphs[i]
    p_element = p._element
    p_element.getparent().remove(p_element)
    parrafos_eliminados += 1

print(f"✅ Eliminados {parrafos_eliminados} párrafos duplicados")
print()

# Guardar el documento
doc.save(ruta)

print(f"Total de párrafos DESPUÉS: {len(doc.paragraphs)}")
print()

print("=" * 80)
print("MODIFICACIÓN COMPLETADA")
print("=" * 80)

input("\nPresiona ENTER para salir...")
