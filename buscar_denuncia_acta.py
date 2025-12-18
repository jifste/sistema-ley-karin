"""
Script para buscar el texto "denuncia presentada" en el acta de entrega
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("BUSCANDO TEXTO 'DENUNCIA PRESENTADA' EN ACTA DE ENTREGA")
print("=" * 80)
print()

ruta = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\SEGUNDA ETAPA\ENTREGA RIOSH\ACTA DE ENTREGA Y RECEPCIÓN CONFORME DEL REGLAMENTO INTERNO DE ORDEN.docx"

doc = Document(ruta)

print(f"Total de párrafos: {len(doc.paragraphs)}")
print()

for i, p in enumerate(doc.paragraphs):
    texto = p.text.strip()
    if "denuncia" in texto.lower() or "presentada" in texto.lower():
        print(f"Párrafo {i}:")
        print(f"  {texto}")
        print()

input("\nPresiona ENTER para salir...")
