"""
Script para verificar el contenido de los documentos generados
Específicamente el acta de descargos y el acta de ratificación
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

carpeta = r"Documentos_7_20251209_174132"

print("=" * 80)
print("VERIFICACIÓN DE DOCUMENTOS GENERADOS")
print("=" * 80)

# 1. Verificar ACTA DE DESCARGOS
print("\n1. ACTA DE AUDIENCIA DENUNCIADO (DESCARGOS)")
print("-" * 80)
try:
    doc = Document(f"{carpeta}\\ACTA DE AUDIENCIA DENUNCIADO_7.docx")
    
    for i, parrafo in enumerate(doc.paragraphs):
        if "comparece ante la Comisión Investigadora" in parrafo.text:
            print(f"\nPárrafo {i}:")
            print(parrafo.text[:500])
            
            # Verificar que tiene los datos correctos
            if "DENUNCIADO1" in parrafo.text:
                print("\n✅ Nombre del denunciado PRESENTE (quien comparece)")
            if "22.222.222-2" in parrafo.text:
                print("✅ RUT del denunciado PRESENTE")
            if "DENUNCIADO1@GMAIL.COM" in parrafo.text:
                print("✅ Correo del denunciado PRESENTE")
            if "DENUNCIANTE1" in parrafo.text:
                print("✅ Nombre del denunciante PRESENTE (quien presentó denuncia)")
            if "11.111.111-1" in parrafo.text:
                print("✅ RUT del denunciante PRESENTE")
            
            # Verificar que NO hay guiones bajos después de los datos
            import re
            if re.search(r'(DENUNCIADO1|DENUNCIANTE1|22\.222\.222-2|11\.111\.111-1|DENUNCIADO1@GMAIL\.COM)\s*_{4,}', parrafo.text):
                print("\n⚠️ ADVERTENCIA: Hay guiones bajos después de los datos")
            else:
                print("✅ No hay guiones bajos residuales")
            break

except Exception as e:
    print(f"❌ ERROR: {e}")

# 2. Verificar ACTA DE RATIFICACIÓN
print("\n\n2. ACTA DE AUDIENCIA DE RATIFICACIÓN")
print("-" * 80)
try:
    doc = Document(f"{carpeta}\\ACTA DE AUDIENCIA DE RATIFICACIÓN DE DENUNCIA Y OFRECIMIENTO DE PRUEBA_7.docx")
    
    for i, parrafo in enumerate(doc.paragraphs):
        if "comparece ante la Comisión Investigadora" in parrafo.text:
            print(f"\nPárrafo {i}:")
            print(parrafo.text[:500])
            
            # Verificar que tiene los datos correctos
            if "DENUNCIANTE1" in parrafo.text:
                print("\n✅ Nombre del denunciante PRESENTE (quien comparece)")
            if "11.111.111-1" in parrafo.text:
                print("✅ RUT del denunciante PRESENTE")
            if "ASD@ASD.COM" in parrafo.text:
                print("✅ Correo del denunciante PRESENTE")
            if "DENUNCIADO1" in parrafo.text:
                print("✅ Nombre del denunciado PRESENTE (contra quien se denuncia)")
            if "22.222.222-2" in parrafo.text:
                print("✅ RUT del denunciado PRESENTE")
            if "DENUNCIADO1@GMAIL.COM" in parrafo.text:
                print("✅ Correo del denunciado PRESENTE")
            
            # Verificar que NO hay guiones bajos después de los datos
            import re
            if re.search(r'(DENUNCIADO1|DENUNCIANTE1|22\.222\.222-2|11\.111\.111-1|ASD@ASD\.COM|DENUNCIADO1@GMAIL\.COM)\s*_{4,}', parrafo.text):
                print("\n⚠️ ADVERTENCIA: Hay guiones bajos después de los datos")
            else:
                print("✅ No hay guiones bajos residuales")
            break

except Exception as e:
    print(f"❌ ERROR: {e}")

print("\n" + "=" * 80)
print("VERIFICACIÓN COMPLETADA")
print("=" * 80)

input("\nPresiona ENTER para salir...")
