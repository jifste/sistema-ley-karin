"""
Script temporal para leer el documento de medidas de resguardo
"""
import os
import sys
from docx import Document

# Configurar encoding para Windows
sys.stdout.reconfigure(encoding='utf-8')

# Buscar el archivo
carpeta = r"plantillas\PRIMERA ETAPA\MEDIDAS DE RESGUARDO"
archivos = os.listdir(carpeta)
print("Archivos encontrados:")
for archivo in archivos:
    print(f"  - {archivo}")
    if archivo.endswith('.docx'):
        ruta_completa = os.path.join(carpeta, archivo)
        print(f"\nLeyendo: {ruta_completa}\n")
        
        doc = Document(ruta_completa)
        
        print("=" * 80)
        print("CONTENIDO DEL DOCUMENTO")
        print("=" * 80)
        
        for i, parrafo in enumerate(doc.paragraphs):
            if parrafo.text.strip():
                print(f"\nPárrafo {i}:")
                print(parrafo.text)
                print(f"  Estilo: {parrafo.style.name}")
                if parrafo.runs:
                    print(f"  Fuente: {parrafo.runs[0].font.name if parrafo.runs[0].font.name else 'Default'}")
                    print(f"  Alineación: {parrafo.alignment}")
