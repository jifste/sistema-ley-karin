"""
Script para analizar qué marcadores tiene la plantilla de Designación de Investigador
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("ANÁLISIS DE PLANTILLA: DESIGNACIÓN DE INVESTIGADOR")
print("=" * 80)
print()

ruta = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\DESIGNACION INVESTIGADOR\DESIGNACIÓN DE INVESTIGADOR PARA PROCEDIMIENTO DE INVESTIGACIÓN INTERNA.docx"

doc = Document(ruta)

print(f"Total de párrafos: {len(doc.paragraphs)}")
print()

# Buscar todos los marcadores {{...}}
import re
marcadores_encontrados = set()

print("CONTENIDO DEL DOCUMENTO:")
print("-" * 80)
for i, p in enumerate(doc.paragraphs):
    texto = p.text
    if texto.strip():
        print(f"Párrafo {i}: {texto[:150]}")
        # Buscar marcadores
        marcadores = re.findall(r'\{\{([^}]+)\}\}', texto)
        marcadores_encontrados.update(marcadores)

print()
print("=" * 80)
print("MARCADORES ENCONTRADOS EN LA PLANTILLA:")
print("=" * 80)
if marcadores_encontrados:
    for marcador in sorted(marcadores_encontrados):
        print(f"  {{{{ {marcador} }}}}")
else:
    print("  ⚠️ No se encontraron marcadores dinámicos")
    print("  El documento se copiará tal cual sin reemplazos")

print()
print("=" * 80)
print("DATOS DISPONIBLES EN EL PORTAL (datos_caso.json):")
print("=" * 80)

import json
with open(r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\datos_caso.json", 'r', encoding='utf-8') as f:
    datos = json.load(f)

for key, value in sorted(datos.items()):
    print(f"  {key}: {value}")

print()
print("=" * 80)

input("\nPresiona ENTER para salir...")
