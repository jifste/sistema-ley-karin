"""
Script para modificar la plantilla del Acta de Entrega y Notificación de Conclusiones
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("MODIFICANDO ACTA DE ENTREGA Y NOTIFICACIÓN DE CONCLUSIONES")
print("=" * 80)
print()

ruta = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\SEGUNDA ETAPA\ENTREGA RIOSH\ACTA DE ENTREGA Y RECEPCIÓN CONFORME DEL REGLAMENTO INTERNO DE ORDEN.docx"

doc = Document(ruta)

cambios_realizados = []

# Modificación 1: Cambiar la fecha estática por marcador dinámico
for i, p in enumerate(doc.paragraphs):
    if "__ de _________ de 2025" in p.text:
        print(f"✓ Párrafo {i} - Fecha estática encontrada")
        print(f"  ANTES: {p.text}")
        p.text = "{{Fecha_Actual}}"
        print(f"  DESPUÉS: {p.text}")
        cambios_realizados.append("Fecha actual reemplazada con marcador dinámico")
        print()
        break

# Modificación 2: Agregar fecha de denuncia después de "denuncia presentada"
for i, p in enumerate(doc.paragraphs):
    if "denuncia presentada con fecha" in p.text.lower():
        print(f"✓ Párrafo {i} - Texto 'denuncia presentada' encontrado")
        print(f"  ANTES: {p.text[:150]}...")
        # Ya tiene el texto, solo verificar
        print(f"  ✓ Ya contiene referencia a fecha")
        cambios_realizados.append("Fecha de denuncia ya presente en el texto")
        print()
        break
    elif "denuncia presentada" in p.text.lower() and "fecha" not in p.text.lower():
        print(f"✓ Párrafo {i} - Texto 'denuncia presentada' encontrado (sin fecha)")
        print(f"  ANTES: {p.text[:150]}...")
        # Agregar la fecha después de "denuncia presentada"
        texto_nuevo = p.text.replace(
            "denuncia presentada",
            "denuncia presentada con fecha {{Fecha_Denuncia}}"
        )
        p.text = texto_nuevo
        print(f"  DESPUÉS: {texto_nuevo[:150]}...")
        cambios_realizados.append("Fecha de denuncia agregada después de 'denuncia presentada'")
        print()
        break

# Modificación 3: Reemplazar datos del denunciante
for i, p in enumerate(doc.paragraphs):
    if "Yo, ____________________" in p.text:
        print(f"✓ Párrafo {i} - Datos del denunciante encontrados")
        print(f"  ANTES: {p.text[:200]}...")
        
        texto_nuevo = p.text
        
        # Reemplazar todos los campos
        texto_nuevo = texto_nuevo.replace(
            "Yo, ____________________",
            "Yo, {{Nombre_Denunciante}}"
        )
        texto_nuevo = texto_nuevo.replace(
            "de nacionalidad ____________________",
            "de nacionalidad {{Nacionalidad_Denunciante}}"
        )
        texto_nuevo = texto_nuevo.replace(
            "cédula de identidad N° ____________________",
            "cédula de identidad N° {{RUT_Denunciante}}"
        )
        texto_nuevo = texto_nuevo.replace(
            "con domicilio en ____________________",
            "con domicilio en {{Domicilio_Denunciante}}"
        )
        texto_nuevo = texto_nuevo.replace(
            "correo electrónico____________________",
            "correo electrónico {{Correo_Denunciante}}"
        )
        texto_nuevo = texto_nuevo.replace(
            "y teléfono ____________________",
            "y teléfono {{Telefono_Denunciante}}"
        )
        
        p.text = texto_nuevo
        print(f"  DESPUÉS: {texto_nuevo[:200]}...")
        cambios_realizados.append("Datos del denunciante reemplazados con marcadores dinámicos")
        print()
        break

# Guardar documento
doc.save(ruta)
print("✅ Documento guardado correctamente")
print()

print("=" * 80)
print("RESUMEN DE CAMBIOS")
print("=" * 80)
for i, cambio in enumerate(cambios_realizados, 1):
    print(f"{i}. {cambio}")

print()
print("=" * 80)
print("MODIFICACIÓN COMPLETADA")
print("=" * 80)

input("\nPresiona ENTER para salir...")
