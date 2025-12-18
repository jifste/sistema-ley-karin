"""
Script para analizar los documentos de comunicación de inicio de investigación
"""
import sys
import glob
from docx import Document
from docx.shared import Pt

sys.stdout.reconfigure(encoding='utf-8')

# Buscar archivos
patron_rrhh = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTI RRHH\*.docx"
patron_pr = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTI PR\*.docx"

archivos_rrhh = [a for a in glob.glob(patron_rrhh) if "BACKUP" not in a]
archivos_pr = [a for a in glob.glob(patron_pr) if "BACKUP" not in a]

print("=" * 80)
print("ANALIZANDO DOCUMENTOS DE COMUNICACIÓN DE INICIO DE INVESTIGACIÓN")
print("=" * 80)
print()

for nombre_doc, archivos in [("RECURSOS HUMANOS", archivos_rrhh), ("PREVENCIÓN DE RIESGOS", archivos_pr)]:
    print(f"\n{'='*80}")
    print(f"DOCUMENTO: {nombre_doc}")
    print(f"{'='*80}\n")
    
    for archivo in archivos:
        try:
            doc = Document(archivo)
            
            print(f"Archivo: {archivo.split(chr(92))[-1]}")
            print()
            
            # Buscar párrafo con individualización
            for i, parrafo in enumerate(doc.paragraphs, 1):
                texto = parrafo.text
                
                # Buscar el párrafo con "presentada por el trabajador"
                if 'presentada por el trabajador' in texto.lower():
                    print(f"PÁRRAFO {i} - INDIVIDUALIZACIÓN:")
                    print(f"Texto: {texto}")
                    print()
                
                # Buscar el párrafo que comienza con "Por la presente"
                if texto.startswith('Por la presente'):
                    print(f"PÁRRAFO {i} - ESTILO DIFERENTE:")
                    print(f"Texto: {texto[:100]}...")
                    print()
                    
                    # Analizar el estilo de fuente
                    for run in parrafo.runs:
                        if run.text.strip():
                            font_name = run.font.name if run.font.name else "No especificada"
                            font_size = run.font.size.pt if run.font.size else "No especificado"
                            print(f"  Fuente: {font_name}, Tamaño: {font_size}")
                            break
                    print()
        
        except Exception as e:
            print(f"ERROR: {e}")
        
        print()

input("\nPresiona ENTER para salir...")
