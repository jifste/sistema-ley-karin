"""
Script para buscar el texto exacto en PRIMERO de las declaraciones
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("BUSCANDO TEXTO EN CLÁUSULA PRIMERO")
print("=" * 80)
print()

rutas = {
    "CANAL": r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\CONFIDENCIALIDAD\DENUNCIANTE\DECLARACIÓN JURADA SIMPLE DE CONFIDENCIALIDAD CANAL.docx",
    "DENUNCIADO": r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\CONFIDENCIALIDAD\DENUNCIADO\DECLARACIÓN JURADA SIMPLE DE CONFIDENCIALIDAD DENUNCIADO.docx",
    "TESTIGO": r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\CONFIDENCIALIDAD\TESTIGO\DECLARACIÓN JURADA SIMPLE DE CONFIDENCIALIDAD TESTIGO.docx"
}

for nombre, ruta in rutas.items():
    print(f"\n{nombre}:")
    print("-" * 80)
    doc = Document(ruta)
    for i, p in enumerate(doc.paragraphs):
        if "PRIMERO" in p.text or "es de" in p.text:
            print(f"Párrafo {i}: {p.text[:200]}")

input("\nPresiona ENTER para salir...")
