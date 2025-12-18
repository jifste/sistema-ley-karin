"""
Script para verificar las modificaciones usando glob
"""
import sys
import os
import glob
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

# Buscar el archivo usando glob
patron = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\MEDIDAS DE RESGUARDO\*.docx"
archivos = glob.glob(patron)

print("=" * 80)
print("VERIFICANDO MODIFICACIONES EN MEDIDAS DE RESGUARDO")
print("=" * 80)
print()

print(f"Archivos encontrados: {len(archivos)}")
for archivo in archivos:
    print(f"  - {os.path.basename(archivo)}")
print()

# Usar el primer archivo que no sea BACKUP
plantilla = None
for archivo in archivos:
    if "BACKUP" not in archivo:
        plantilla = archivo
        break

if not plantilla:
    print("ERROR: No se encontró la plantilla")
    input("\nPresiona ENTER para salir...")
    sys.exit(1)

print(f"Usando: {os.path.basename(plantilla)}")
print()

try:
    doc = Document(plantilla)
    
    print("VERIFICACIÓN DE MODIFICACIONES SOLICITADAS:")
    print()
    
    # 1. Verificar que NO hay texto en cursiva
    print("1. Verificando eliminación de cursiva...")
    tiene_cursiva = False
    for i, parrafo in enumerate(doc.paragraphs[:15], 1):
        for run in parrafo.runs:
            if run.italic and run.text.strip():
                tiene_cursiva = True
                print(f"   ❌ Párrafo {i} tiene cursiva: '{run.text[:50]}'")
    
    if not tiene_cursiva:
        print("   ✅ No se encontró texto en cursiva")
    print()
    
    # 2. Verificar que después de "entre" hay marcadores para datos de empresa
    print("2. Verificando individualización de empresa después de 'entre'...")
    encontrado_entre = False
    for i, parrafo in enumerate(doc.paragraphs[:15], 1):
        texto = parrafo.text.lower()
        if 'entre' in texto:
            print(f"   Párrafo {i}: {parrafo.text[:200]}")
            if '{{' in parrafo.text or 'Nombre_Empresa' in parrafo.text:
                print("   ✅ Contiene marcadores de empresa")
                encontrado_entre = True
            else:
                print("   ❌ NO contiene marcadores de empresa")
    
    if not encontrado_entre:
        print("   ⚠️ No se encontró 'entre' con marcadores")
    print()
    
    # 3. Verificar que después de "y," hay marcadores para denunciante
    print("3. Verificando individualización de denunciante después de 'y,'...")
    encontrado_denunciante = False
    for i, parrafo in enumerate(doc.paragraphs[:15], 1):
        texto = parrafo.text
        if 'y,' in texto or 'y, ' in texto:
            print(f"   Párrafo {i}: {parrafo.text[:200]}")
            if '{{' in parrafo.text or 'Denunciante' in parrafo.text:
                print("   ✅ Contiene marcadores de denunciante")
                encontrado_denunciante = True
            else:
                print("   ❌ NO contiene marcadores de denunciante")
    
    if not encontrado_denunciante:
        print("   ⚠️ No se encontró 'y,' con marcadores")
    print()
    
    # Mostrar los primeros párrafos completos
    print("=" * 80)
    print("PRIMEROS PÁRRAFOS DEL DOCUMENTO:")
    print("=" * 80)
    for i, parrafo in enumerate(doc.paragraphs[:5], 1):
        if parrafo.text.strip():
            print(f"\nPárrafo {i}:")
            print(parrafo.text)
            print()

except Exception as e:
    print(f"ERROR: {e}")
    import traceback
    traceback.print_exc()

input("\nPresiona ENTER para salir...")
