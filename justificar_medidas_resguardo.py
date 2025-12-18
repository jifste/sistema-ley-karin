"""
Script para aplicar justificación a la plantilla de Medidas de Resguardo
"""
import sys
import glob
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

sys.stdout.reconfigure(encoding='utf-8')

# Buscar el archivo
patron = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\MEDIDAS DE RESGUARDO\*.docx"
archivos = glob.glob(patron)

print("=" * 80)
print("APLICANDO JUSTIFICACIÓN AL DOCUMENTO DE MEDIDAS DE RESGUARDO")
print("=" * 80)
print()

# Procesar ambos archivos (principal y backup)
for archivo in archivos:
    nombre = archivo.split('\\')[-1]
    print(f"Procesando: {nombre}")
    
    try:
        doc = Document(archivo)
        
        parrafos_modificados = 0
        
        # Aplicar justificación a todos los párrafos
        for parrafo in doc.paragraphs:
            # Solo justificar párrafos con texto (no vacíos)
            if parrafo.text.strip():
                # Verificar si es un título (generalmente centrado)
                es_titulo = False
                if parrafo.text.strip() in ["ADOPCIÓN DE MEDIDAS DE RESGUARDO", "LEY KARIN"]:
                    # Mantener títulos centrados
                    parrafo.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    es_titulo = True
                else:
                    # Aplicar justificación al resto
                    parrafo.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    parrafos_modificados += 1
        
        # Aplicar justificación a tablas también
        for tabla in doc.tables:
            for fila in tabla.rows:
                for celda in fila.cells:
                    for parrafo in celda.paragraphs:
                        if parrafo.text.strip():
                            parrafo.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                            parrafos_modificados += 1
        
        # Guardar el documento
        doc.save(archivo)
        print(f"  ✅ Justificados {parrafos_modificados} párrafos")
        
    except Exception as e:
        print(f"  ❌ ERROR: {e}")
    
    print()

print("=" * 80)
print("PROCESO COMPLETADO")
print("=" * 80)

input("\nPresiona ENTER para salir...")
