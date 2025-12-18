"""
Script para completar las modificaciones en cláusula PRIMERO
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("COMPLETANDO MODIFICACIONES EN CLÁUSULA PRIMERO")
print("=" * 80)
print()

# CANAL
print("CANAL:")
print("-" * 80)
ruta_canal = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\CONFIDENCIALIDAD\DENUNCIANTE\DECLARACIÓN JURADA SIMPLE DE CONFIDENCIALIDAD CANAL.docx"
doc_canal = Document(ruta_canal)

for i, p in enumerate(doc_canal.paragraphs):
    if "(Indicar si es denunciante, denunciado/a, testigo u otro)" in p.text:
        print(f"✓ Párrafo {i} encontrado")
        print(f"  ANTES: {p.text}")
        nuevo_texto = p.text.replace(" (Indicar si es denunciante, denunciado/a, testigo u otro)", "")
        p.text = nuevo_texto
        print(f"  DESPUÉS: {nuevo_texto}")
        print()
        break

doc_canal.save(ruta_canal)
print("✅ CANAL guardado")
print()

# DENUNCIADO
print("DENUNCIADO:")
print("-" * 80)
ruta_denunciado = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\CONFIDENCIALIDAD\DENUNCIADO\DECLARACIÓN JURADA SIMPLE DE CONFIDENCIALIDAD DENUNCIADO.docx"
doc_denunciado = Document(ruta_denunciado)

for i, p in enumerate(doc_denunciado.paragraphs):
    if "(Indicar si es denunciante, denunciado/a, testigo u otro)" in p.text:
        print(f"✓ Párrafo {i} encontrado")
        print(f"  ANTES: {p.text}")
        nuevo_texto = p.text.replace(" (Indicar si es denunciante, denunciado/a, testigo u otro)", "")
        p.text = nuevo_texto
        print(f"  DESPUÉS: {nuevo_texto}")
        print()
        break

doc_denunciado.save(ruta_denunciado)
print("✅ DENUNCIADO guardado")
print()

# TESTIGO
print("TESTIGO:")
print("-" * 80)
ruta_testigo = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\CONFIDENCIALIDAD\TESTIGO\DECLARACIÓN JURADA SIMPLE DE CONFIDENCIALIDAD TESTIGO.docx"
doc_testigo = Document(ruta_testigo)

for i, p in enumerate(doc_testigo.paragraphs):
    if "(Indicar cargo o función)" in p.text:
        print(f"✓ Párrafo {i} encontrado")
        print(f"  ANTES: {p.text[:200]}")
        nuevo_texto = p.text.replace(" (Indicar cargo o función)", "")
        p.text = nuevo_texto
        print(f"  DESPUÉS: {nuevo_texto[:200]}")
        print()
        break

doc_testigo.save(ruta_testigo)
print("✅ TESTIGO guardado")
print()

print("=" * 80)
print("TODAS LAS MODIFICACIONES COMPLETADAS")
print("=" * 80)
print()
print("RESUMEN TOTAL:")
print("  CANAL: 2 cambios (PRIMERO + SEGUNDO)")
print("  DENUNCIADO: 2 cambios (PRIMERO + SEGUNDO)")
print("  TESTIGO: 2 cambios (PRIMERO + SEGUNDO)")

input("\nPresiona ENTER para salir...")
