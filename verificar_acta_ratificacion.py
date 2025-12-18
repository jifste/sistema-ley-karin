"""
Script para verificar los cambios en la plantilla ACTA DE AUDIENCIA DE RATIFICACIÓN
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

plantilla = r"plantillas\SEGUNDA ETAPA\AUDIENCIA DENUNCIANTE\ACTA DE AUDIENCIA DE RATIFICACIÓN DE DENUNCIA Y OFRECIMIENTO DE PRUEBA.docx"

print("=" * 80)
print("VERIFICANDO: ACTA DE AUDIENCIA DE RATIFICACIÓN")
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
                '{{Nombre_Denunciante}}',
                '{{RUT_Denunciante}}',
                '{{Cargo_Denunciante}}',
                '{{Correo_Denunciante}}',
                '{{Tipo_Acoso}}',
                '{{Nombre_Denunciado}}',
                '{{RUT_Denunciado}}',
                '{{Cargo_Denunciado}}',
                '{{Correo_Denunciado}}'
            ]
            
            print("\n✅ Verificación de marcadores:")
            for marcador in marcadores:
                if marcador in parrafo.text:
                    print(f"  ✓ {marcador} - PRESENTE")
                else:
                    print(f"  ✗ {marcador} - FALTANTE")
    
except Exception as e:
    print(f"ERROR: {e}")

input("\nPresiona ENTER para salir...")
