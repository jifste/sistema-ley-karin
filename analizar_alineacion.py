"""
Script para analizar la alineación de los párrafos en las plantillas
"""
import sys
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

sys.stdout.reconfigure(encoding='utf-8')

# Mapeo de valores de alineación
ALINEACION = {
    None: "None (Izquierda por defecto)",
    WD_ALIGN_PARAGRAPH.LEFT: "Izquierda",
    WD_ALIGN_PARAGRAPH.CENTER: "Centro",
    WD_ALIGN_PARAGRAPH.RIGHT: "Derecha",
    WD_ALIGN_PARAGRAPH.JUSTIFY: "Justificado"
}

print("=" * 80)
print("ANÁLISIS DE PLANTILLA RRHH")
print("=" * 80)

doc_rrhh = Document(r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTI RRHH\Aviso de Inicio de Investigación RRHH.docx")

for i, p in enumerate(doc_rrhh.paragraphs[:10]):
    texto = p.text[:80].replace('\n', ' ')
    alineacion = ALINEACION.get(p.alignment, f"Valor: {p.alignment}")
    print(f"\nPárrafo {i}:")
    print(f"  Texto: {texto}...")
    print(f"  Alineación: {alineacion}")

print("\n" + "=" * 80)
print("ANÁLISIS DE PLANTILLA PR")
print("=" * 80)

doc_pr = Document(r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTI PR\Aviso de Inicio de Investigación PR.docx")

for i, p in enumerate(doc_pr.paragraphs[:10]):
    texto = p.text[:80].replace('\n', ' ')
    alineacion = ALINEACION.get(p.alignment, f"Valor: {p.alignment}")
    print(f"\nPárrafo {i}:")
    print(f"  Texto: {texto}...")
    print(f"  Alineación: {alineacion}")

input("\nPresiona ENTER para salir...")
