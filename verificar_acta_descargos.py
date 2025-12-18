"""
Script para verificar los cambios en la plantilla ACTA DE AUDIENCIA DENUNCIADO
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

plantilla = r"plantillas\SEGUNDA ETAPA\AUDIENCIA DENUNCIADO\ACTA DE AUDIENCIA DENUNCIADO.docx"

print("=" * 80)
print("VERIFICANDO: ACTA DE AUDIENCIA DENUNCIADO (DESCARGOS)")
print("=" * 80)

try:
    doc = Document(plantilla)
    
    # Buscar el párrafo modificado
    for i, parrafo in enumerate(doc.paragraphs):
        if "comparece ante la Comisión Investigadora" in parrafo.text:
            print(f"\n📋 Párrafo {i} (MODIFICADO):")
            print("-" * 80)
            print(parrafo.text)
            print("-" * 80)
            
            # Verificar que contiene los marcadores
            marcadores = [
                '{{Nombre_Denunciado}}',
                '{{RUT_Denunciado}}',
                '{{Cargo_Denunciado}}',
                '{{Correo_Denunciado}}',
                '{{Nombre_Denunciante}}',
                '{{RUT_Denunciante}}',
                '{{Cargo_Denunciante}}'
            ]
            
            print("\n✅ Verificación de marcadores:")
            for marcador in marcadores:
                if marcador in parrafo.text:
                    print(f"  ✓ {marcador} - PRESENTE")
                else:
                    print(f"  ✗ {marcador} - FALTANTE")
            
            # Verificar que NO hay guiones bajos después de los marcadores
            import re
            if re.search(r'{{[^}]+}}\s*_{4,}', parrafo.text):
                print("\n  ⚠️ ADVERTENCIA: Se encontraron guiones bajos después de marcadores")
            else:
                print("\n  ✓ No hay guiones bajos residuales después de los marcadores")
    
except Exception as e:
    print(f"ERROR: {e}")

input("\nPresiona ENTER para salir...")
