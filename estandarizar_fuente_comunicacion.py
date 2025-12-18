"""
Script para estandarizar TODA la fuente a Times New Roman en las plantillas
"""
import sys
import glob
from docx import Document
from docx.shared import Pt

sys.stdout.reconfigure(encoding='utf-8')

# Buscar archivos
patron_rrhh = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTI RRHH\*.docx"
patron_pr = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTI PR\*.docx"

archivos_rrhh = glob.glob(patron_rrhh)
archivos_pr = glob.glob(patron_pr)

print("=" * 80)
print("ESTANDARIZANDO FUENTE A TIMES NEW ROMAN EN TODO EL DOCUMENTO")
print("=" * 80)
print()

todos_archivos = archivos_rrhh + archivos_pr

for archivo in todos_archivos:
    nombre = archivo.split('\\')[-1]
    print(f"Procesando: {nombre}")
    
    try:
        doc = Document(archivo)
        
        runs_modificados = 0
        
        # Aplicar Times New Roman a TODOS los párrafos
        for parrafo in doc.paragraphs:
            for run in parrafo.runs:
                if run.text.strip():  # Solo si tiene texto
                    run.font.name = 'Times New Roman'
                    # Si no tiene tamaño definido, usar 12pt
                    if not run.font.size:
                        run.font.size = Pt(12)
                    runs_modificados += 1
        
        # Aplicar Times New Roman a tablas también
        for tabla in doc.tables:
            for fila in tabla.rows:
                for celda in fila.cells:
                    for parrafo in celda.paragraphs:
                        for run in parrafo.runs:
                            if run.text.strip():
                                run.font.name = 'Times New Roman'
                                if not run.font.size:
                                    run.font.size = Pt(12)
                                runs_modificados += 1
        
        # Guardar el documento
        doc.save(archivo)
        print(f"  ✅ Estandarizados {runs_modificados} fragmentos de texto")
        
    except Exception as e:
        print(f"  ❌ ERROR: {e}")
        import traceback
        traceback.print_exc()
    
    print()

print("=" * 80)
print("PROCESO COMPLETADO")
print("=" * 80)
print()
print("✅ Todos los textos ahora usan Times New Roman")

input("\nPresiona ENTER para salir...")
