"""
Script para listar archivos y encontrar el nombre exacto
"""
import sys
import os
import glob

sys.stdout.reconfigure(encoding='utf-8')

base_path = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final"
carpeta = os.path.join(base_path, "plantillas", "PRIMERA ETAPA", "MEDIDAS DE RESGUARDO")

print("=" * 80)
print("LISTANDO ARCHIVOS EN MEDIDAS DE RESGUARDO")
print("=" * 80)

try:
    # Listar todos los archivos .docx
    archivos = glob.glob(os.path.join(carpeta, "*.docx"))
    
    for i, archivo in enumerate(archivos, 1):
        print(f"\n{i}. {os.path.basename(archivo)}")
        print(f"   Ruta completa: {archivo}")
        print(f"   Existe: {os.path.exists(archivo)}")
    
    # Intentar leer el primer archivo
    if archivos:
        print("\n" + "=" * 80)
        print("INTENTANDO LEER EL PRIMER ARCHIVO")
        print("=" * 80)
        
        from docx import Document
        doc = Document(archivos[0])
        
        print(f"\n✅ Archivo leído exitosamente: {os.path.basename(archivos[0])}")
        print(f"Total de párrafos: {len(doc.paragraphs)}")
        
        # Mostrar primeros 5 párrafos
        for i, parrafo in enumerate(doc.paragraphs[:5], 1):
            if parrafo.text.strip():
                print(f"\nPárrafo {i}: {parrafo.text[:100]}")
    
except Exception as e:
    print(f"ERROR: {e}")
    import traceback
    traceback.print_exc()

input("\nPresiona ENTER para salir...")
