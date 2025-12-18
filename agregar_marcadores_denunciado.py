"""
Script para agregar marcadores del denunciado en el encabezado
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("AGREGANDO INDIVIDUALIZACIÓN DEL DENUNCIADO")
print("=" * 80)
print()

ruta = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\CONFIDENCIALIDAD\DENUNCIADO\DECLARACIÓN JURADA SIMPLE DE CONFIDENCIALIDAD DENUNCIADO.docx"

doc = Document(ruta)

# Buscar el párrafo con "Yo, ____, de nacionalidad..."
for i, p in enumerate(doc.paragraphs):
    texto = p.text
    
    if "Yo, ____________________" in texto and "de nacionalidad" in texto:
        print(f"✓ Párrafo {i} encontrado")
        print(f"  ANTES: {texto[:200]}...")
        print()
        
        # Reemplazar las líneas en blanco con marcadores del denunciado
        nuevo_texto = texto.replace(
            "Yo, ____________________",
            "Yo, {{Nombre_Denunciado}}"
        )
        nuevo_texto = nuevo_texto.replace(
            "de nacionalidad ____________________",
            "de nacionalidad {{Nacionalidad_Denunciado}}"
        )
        nuevo_texto = nuevo_texto.replace(
            "cédula de identidad N° ____________________",
            "cédula de identidad N° {{RUT_Denunciado}}"
        )
        nuevo_texto = nuevo_texto.replace(
            "con domicilio en ____________________",
            "con domicilio en {{Domicilio_Denunciado}}"
        )
        nuevo_texto = nuevo_texto.replace(
            "correo electrónico ____________________",
            "correo electrónico {{Correo_Denunciado}}"
        )
        nuevo_texto = nuevo_texto.replace(
            "y teléfono ____________________",
            "y teléfono {{Telefono_Denunciado}}"
        )
        
        p.text = nuevo_texto
        
        print(f"  DESPUÉS: {nuevo_texto[:200]}...")
        print()
        print("✅ Marcadores agregados:")
        print("  - {{Nombre_Denunciado}}")
        print("  - {{Nacionalidad_Denunciado}}")
        print("  - {{RUT_Denunciado}}")
        print("  - {{Domicilio_Denunciado}}")
        print("  - {{Correo_Denunciado}}")
        print("  - {{Telefono_Denunciado}}")
        break

doc.save(ruta)
print()
print("=" * 80)
print("MODIFICACIÓN COMPLETADA")
print("=" * 80)

input("\nPresiona ENTER para salir...")
