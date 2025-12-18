"""
Script para analizar la estructura de las plantillas de notificación
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("ANALIZANDO PLANTILLAS DE NOTIFICACIÓN")
print("=" * 80)
print()

# Plantilla PRESENCIAL (con problema)
print("PLANTILLA PRESENCIAL:")
print("-" * 80)
ruta_presencial = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIANTE\NOTIFICACION INICIO MAS CITACION PRESENCIAL DENUNCIANTE.docx"
doc_presencial = Document(ruta_presencial)

print(f"Total de párrafos: {len(doc_presencial.paragraphs)}")
print()

# Mostrar los últimos 20 párrafos para ver el contenido duplicado
print("Últimos 20 párrafos:")
for i, p in enumerate(doc_presencial.paragraphs[-20:], start=len(doc_presencial.paragraphs)-20):
    texto = p.text.strip()
    if texto:
        print(f"Párrafo {i}: {texto[:100]}...")
print()
print()

# Plantilla TELEMÁTICA (correcta)
print("PLANTILLA TELEMÁTICA (CORRECTA):")
print("-" * 80)
ruta_telematica = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIANTE\NOTIFICACION INICIO MAS CITACION TELEMATICA DENUNCIANTE.docx"
doc_telematica = Document(ruta_telematica)

print(f"Total de párrafos: {len(doc_telematica.paragraphs)}")
print()

# Mostrar los últimos 20 párrafos
print("Últimos 20 párrafos:")
for i, p in enumerate(doc_telematica.paragraphs[-20:], start=len(doc_telematica.paragraphs)-20):
    texto = p.text.strip()
    if texto:
        print(f"Párrafo {i}: {texto[:100]}...")

input("\nPresiona ENTER para salir...")
