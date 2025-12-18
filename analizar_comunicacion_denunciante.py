"""
Script para analizar Comunicación denunciante
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

# Ruta al documento
archivo = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\SEGUNDA ETAPA\NOTI PARTES ENTREGA INFORME FINAL\DENUNCIANTE\Comunicancion denunciante.docx"

print("=" * 80)
print("ANALIZANDO COMUNICACIÓN DENUNCIANTE")
print("=" * 80)
print()

try:
    doc = Document(archivo)
    
    print("TODOS LOS PÁRRAFOS DEL DOCUMENTO:")
    print("=" * 80)
    
    for i, parrafo in enumerate(doc.paragraphs, 1):
        if parrafo.text.strip():
            print(f"\nPárrafo {i}:")
            print(parrafo.text)

except Exception as e:
    print(f"ERROR: {e}")
    import traceback
    traceback.print_exc()

input("\nPresiona ENTER para salir...")
