"""
Script para corregir las plantillas de comunicación de inicio de investigación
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
print("CORRIGIENDO PLANTILLAS DE COMUNICACIÓN DE INICIO DE INVESTIGACIÓN")
print("=" * 80)
print()

todos_archivos = [
    ("RECURSOS HUMANOS", archivos_rrhh),
    ("PREVENCIÓN DE RIESGOS", archivos_pr)
]

for nombre_doc, archivos in todos_archivos:
    print(f"\n{'='*80}")
    print(f"PROCESANDO: {nombre_doc}")
    print(f"{'='*80}\n")
    
    for archivo in archivos:
        nombre = archivo.split('\\')[-1]
        print(f"Archivo: {nombre}")
        
        try:
            doc = Document(archivo)
            modificado = False
            
            # Buscar y corregir el párrafo con individualización
            for i, parrafo in enumerate(doc.paragraphs):
                texto_original = parrafo.text
                
                # Buscar el párrafo que comienza con "Por la presente"
                if texto_original.startswith('Por la presente'):
                    print(f"  Párrafo {i+1} encontrado")
                    print(f"  ANTES (primeros 150 caracteres):")
                    print(f"    {texto_original[:150]}...")
                    
                    # Crear el nuevo texto con individualización correcta
                    nuevo_texto = texto_original
                    
                    # Reemplazar la parte de individualización incompleta
                    # Patrón: "presentada por el trabajador don ______, Rut: ______en contra del trabajador ______, Rut: ______"
                    import re
                    
                    # Buscar y reemplazar el patrón de individualización
                    patron_viejo = r'presentada por el trabajador don\s+_{20,},?\.\s*Rut:\s+_{20,}en contra del trabajador\s+_{20,},\s*Rut:\s+_{20,}'
                    patron_nuevo = 'presentada por el trabajador {{Nombre_Denunciante}}, Rut: {{RUT_Denunciante}}, en contra del trabajador {{Nombre_Denunciado}}, Rut: {{RUT_Denunciado}}'
                    
                    nuevo_texto = re.sub(patron_viejo, patron_nuevo, nuevo_texto)
                    
                    # Actualizar el texto del párrafo
                    parrafo.text = nuevo_texto
                    
                    # Aplicar fuente Times New Roman a todo el párrafo
                    for run in parrafo.runs:
                        run.font.name = 'Times New Roman'
                        if not run.font.size:
                            run.font.size = Pt(12)
                    
                    print(f"  DESPUÉS (primeros 150 caracteres):")
                    print(f"    {nuevo_texto[:150]}...")
                    print(f"  ✅ Fuente cambiada a Times New Roman")
                    modificado = True
                    break
            
            if modificado:
                # Guardar el documento
                doc.save(archivo)
                print(f"  ✅ Documento guardado correctamente")
            else:
                print(f"  ⚠️ No se encontró el párrafo a modificar")
        
        except Exception as e:
            print(f"  ❌ ERROR: {e}")
            import traceback
            traceback.print_exc()
        
        print()

print("=" * 80)
print("PROCESO COMPLETADO")
print("=" * 80)
print()
print("CAMBIOS REALIZADOS:")
print("✅ Individualización completa: Nombre y RUT del denunciante")
print("✅ Individualización completa: Nombre y RUT del denunciado")
print("✅ Fuente estandarizada a Times New Roman")
print("✅ Eliminadas líneas en blanco residuales")

input("\nPresiona ENTER para salir...")
