"""
Script para analizar el acta de entrega y notificación de conclusiones
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("ANÁLISIS DE ACTA DE ENTREGA Y NOTIFICACIÓN DE CONCLUSIONES")
print("=" * 80)
print()

ruta = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\SEGUNDA ETAPA\ENTREGA RIOSH\ACTA DE ENTREGA Y RECEPCIÓN CONFORME DEL REGLAMENTO INTERNO DE ORDEN.docx"

doc = Document(ruta)

print(f"Total de párrafos: {len(doc.paragraphs)}")
print()

for i, p in enumerate(doc.paragraphs[:15]):
    texto = p.text.strip()
    if texto:
        print(f"Párrafo {i}:")
        print(f"  {texto}")
        print()

input("\nPresiona ENTER para salir...")
