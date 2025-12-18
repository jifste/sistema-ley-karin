"""
Script para modificar la comunicación al denunciante con fecha de denuncia
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("MODIFICANDO COMUNICACIÓN AL DENUNCIANTE")
print("=" * 80)
print()

ruta = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\SEGUNDA ETAPA\NOTI PARTES ENTREGA INFORME FINAL\DENUNCIANTE\Comunicancion denunciante.docx"

doc = Document(ruta)

cambios_realizados = []

# Buscar el párrafo con "Este proceso se originó a raíz de la denuncia presentada"
for i, p in enumerate(doc.paragraphs):
    if "Este proceso se originó a raíz de la denuncia presentada" in p.text:
        print(f"✓ Párrafo {i} encontrado")
        print(f"  ANTES: {p.text[:200]}...")
        print()
        
        # Reemplazar los campos
        texto_nuevo = p.text
        
        # Reemplazar fecha de denuncia
        texto_nuevo = texto_nuevo.replace(
            "denuncia presentada con fecha ____________________",
            "denuncia presentada con fecha {{Fecha_Denuncia}}"
        )
        
        # Reemplazar nombre del denunciante
        texto_nuevo = texto_nuevo.replace(
            "por____________________,",
            "por {{Nombre_Denunciante}},"
        )
        
        # Reemplazar RUT del denunciante
        texto_nuevo = texto_nuevo.replace(
            "RUT ____________________,",
            "RUT {{RUT_Denunciante}},"
        )
        
        # Reemplazar presuntos hechos constitutivos
        texto_nuevo = texto_nuevo.replace(
            "presuntos hechos constitutivos ____________________.",
            "presuntos hechos constitutivos de {{Tipo_Acoso}}."
        )
        
        p.text = texto_nuevo
        print(f"  DESPUÉS: {texto_nuevo[:200]}...")
        print()
        cambios_realizados.append("Fecha de denuncia agregada")
        cambios_realizados.append("Nombre del denunciante agregado")
        cambios_realizados.append("RUT del denunciante agregado")
        cambios_realizados.append("Tipo de acoso agregado")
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
