"""
Script para corregir la individualización en la declaración jurada del denunciado
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("CORRIGIENDO INDIVIDUALIZACIÓN EN DECLARACIÓN JURADA - DENUNCIADO")
print("=" * 80)
print()

ruta = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\CONFIDENCIALIDAD\DENUNCIADO\DECLARACIÓN JURADA SIMPLE DE CONFIDENCIALIDAD DENUNCIADO.docx"

doc = Document(ruta)

# Buscar el párrafo con la individualización (primer párrafo con datos personales)
for i, p in enumerate(doc.paragraphs):
    texto = p.text
    
    # Buscar el párrafo que contiene "Yo, DENUNCIANTE1, de nacionalidad..."
    if "Yo," in texto and "de nacionalidad" in texto and "cédula de identidad" in texto:
        print(f"✓ Párrafo {i} - Individualización encontrada")
        print(f"  ANTES: {texto[:150]}...")
        print()
        
        # Reemplazar todos los marcadores del denunciante por los del denunciado
        nuevo_texto = texto.replace("{{Nombre_Denunciante}}", "{{Nombre_Denunciado}}")
        nuevo_texto = nuevo_texto.replace("{{RUT_Denunciante}}", "{{RUT_Denunciado}}")
        nuevo_texto = nuevo_texto.replace("{{Nacionalidad_Denunciante}}", "{{Nacionalidad_Denunciado}}")
        nuevo_texto = nuevo_texto.replace("{{Domicilio_Denunciante}}", "{{Domicilio_Denunciado}}")
        nuevo_texto = nuevo_texto.replace("{{Correo_Denunciante}}", "{{Correo_Denunciado}}")
        nuevo_texto = nuevo_texto.replace("{{Telefono_Denunciante}}", "{{Telefono_Denunciado}}")
        
        p.text = nuevo_texto
        
        print(f"  DESPUÉS: {nuevo_texto[:150]}...")
        print()
        print("✅ Cambios realizados:")
        print("  - Nombre_Denunciante → Nombre_Denunciado")
        print("  - RUT_Denunciante → RUT_Denunciado")
        print("  - Nacionalidad_Denunciante → Nacionalidad_Denunciado")
        print("  - Domicilio_Denunciante → Domicilio_Denunciado")
        print("  - Correo_Denunciante → Correo_Denunciado")
        print("  - Telefono_Denunciante → Telefono_Denunciado")
        break

doc.save(ruta)
print()
print("=" * 80)
print("MODIFICACIÓN COMPLETADA")
print("=" * 80)

input("\nPresiona ENTER para salir...")
