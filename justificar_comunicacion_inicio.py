"""
Script para aplicar justificación a las plantillas de comunicación
"""
import sys
import glob
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

sys.stdout.reconfigure(encoding='utf-8')

# Buscar archivos
patron_rrhh = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTI RRHH\*.docx"
patron_pr = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTI PR\*.docx"

archivos_rrhh = glob.glob(patron_rrhh)
archivos_pr = glob.glob(patron_pr)

print("=" * 80)
print("APLICANDO JUSTIFICACIÓN A COMUNICACIONES DE INICIO")
print("=" * 80)
print()

todos_archivos = archivos_rrhh + archivos_pr

for archivo in todos_archivos:
    nombre = archivo.split('\\')[-1]
    print(f"Procesando: {nombre}")
    
    try:
        doc = Document(archivo)
        
        parrafos_modificados = 0
        
        # Aplicar justificación a todos los párrafos
        for parrafo in doc.paragraphs:
            if parrafo.text.strip():
                # Verificar si es un título (generalmente centrado o alineado a la derecha)
                es_especial = False
                
                # Mantener alineación especial para títulos y fechas
                if any(x in parrafo.text for x in ['Ciudad de', 'Punta Arenas,', 'A: Jefe']):
                    es_especial = True
                else:
                    # Aplicar justificación al resto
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
