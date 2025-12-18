"""
Script para analizar el contenido exacto de la plantilla
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("ANALIZANDO CONTENIDO DE PLANTILLA")
print("=" * 80)
print()

ruta = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\DESIGNACION INVESTIGADOR\DESIGNACIÓN DE INVESTIGADOR PARA PROCEDIMIENTO DE INVESTIGACIÓN INTERNA.docx"

doc = Document(ruta)

print(f"Total de párrafos: {len(doc.paragraphs)}")
print()

# Mostrar todos los párrafos para encontrar el formato exacto
print("TODOS LOS PÁRRAFOS:")
print("-" * 80)
for i, p in enumerate(doc.paragraphs):
    texto = p.text
    if texto.strip():
        print(f"Párrafo {i}: '{texto}'")

input("\nPresiona ENTER para salir...")
