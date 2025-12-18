"""
Script para verificar el párrafo completo con "y,"
"""
import sys
import glob
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

# Buscar el archivo
patron = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\MEDIDAS DE RESGUARDO\*.docx"
archivos = glob.glob(patron)
plantilla = [a for a in archivos if "BACKUP" not in a][0]

print("=" * 80)
print("ANÁLISIS DETALLADO DEL DOCUMENTO")
print("=" * 80)
print()

doc = Document(plantilla)

# Buscar el párrafo que contiene "entre"
for i, parrafo in enumerate(doc.paragraphs, 1):
    if 'entre' in parrafo.text.lower():
        print(f"Párrafo {i} (contiene 'entre'):")
        print(parrafo.text)
        print()
        print("Análisis:")
        
        # Verificar "entre" + empresa
        if 'entre' in parrafo.text and '{{Nombre_Empresa}}' in parrafo.text:
            print("✅ Después de 'entre' hay individualización de empresa")
        else:
            print("❌ Después de 'entre' NO hay individualización de empresa")
        
        # Verificar "y," o "y " + denunciante
        if ('y,' in parrafo.text or 'y {{Nombre_Denunciante}}' in parrafo.text) and '{{Nombre_Denunciante}}' in parrafo.text:
            # Buscar la posición de "y" antes del denunciante
            texto = parrafo.text
            pos_y = texto.find('y {{Nombre_Denunciante}}')
            if pos_y > 0:
                contexto_antes = texto[max(0, pos_y-50):pos_y+30]
                print(f"✅ Después de 'y' hay individualización de denunciante")
                print(f"   Contexto: ...{contexto_antes}...")
            else:
                print("❌ No se encontró 'y' antes de denunciante")
        else:
            print("❌ Después de 'y,' NO hay individualización de denunciante")
        
        print()
        break

input("\nPresiona ENTER para salir...")
