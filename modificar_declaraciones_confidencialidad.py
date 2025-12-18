"""
Script para modificar las tres plantillas de declaración jurada de confidencialidad
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

print("=" * 80)
print("MODIFICANDO PLANTILLAS DE DECLARACIÓN JURADA DE CONFIDENCIALIDAD")
print("=" * 80)
print()

# TAREA 1: CANAL (está en carpeta DENUNCIANTE)
print("TAREA 1: DECLARACIÓN JURADA - CANAL")
print("-" * 80)

ruta_canal = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\CONFIDENCIALIDAD\DENUNCIANTE\DECLARACIÓN JURADA SIMPLE DE CONFIDENCIALIDAD CANAL.docx"

doc_canal = Document(ruta_canal)
cambios_canal = []

for i, p in enumerate(doc_canal.paragraphs):
    texto = p.text
    
    # Modificación 1: Eliminar texto entre paréntesis en PRIMERO
    if "es de (Indicar si es denunciante, DENUNCIADO1)" in texto:
        print(f"✓ Párrafo {i} - Cláusula PRIMERO encontrada")
        print(f"  ANTES: {texto[:150]}...")
        nuevo_texto = texto.replace("es de (Indicar si es denunciante, DENUNCIADO1)", "es de ")
        p.text = nuevo_texto
        print(f"  DESPUÉS: {nuevo_texto[:150]}...")
        cambios_canal.append("Eliminado texto entre paréntesis en PRIMERO")
        print()
    
    # Modificación 2: Agregar individualización del denunciado en SEGUNDO
    if "de don(a)" in texto:
        print(f"✓ Párrafo {i} - Texto 'de don(a)' encontrado")
        print(f"  ANTES: {texto[:150]}...")
        nuevo_texto = texto.replace("de don(a)", "de don(a) {{Nombre_Denunciado}}, RUT {{RUT_Denunciado}},")
        p.text = nuevo_texto
        print(f"  DESPUÉS: {nuevo_texto[:150]}...")
        cambios_canal.append("Agregada individualización del denunciado después de 'de don(a)'")
        print()

doc_canal.save(ruta_canal)
print(f"✅ Documento CANAL guardado - {len(cambios_canal)} cambios")
print()

# TAREA 2: DENUNCIADO
print("TAREA 2: DECLARACIÓN JURADA - DENUNCIADO")
print("-" * 80)

ruta_denunciado = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\CONFIDENCIALIDAD\DENUNCIADO\DECLARACIÓN JURADA SIMPLE DE CONFIDENCIALIDAD DENUNCIADO.docx"

doc_denunciado = Document(ruta_denunciado)
cambios_denunciado = []

for i, p in enumerate(doc_denunciado.paragraphs):
    texto = p.text
    
    # Modificación 1: Eliminar texto entre paréntesis en PRIMERO
    if "es de (Indicar si es denunciante, DENUNCIADO1)" in texto:
        print(f"✓ Párrafo {i} - Cláusula PRIMERO encontrada")
        print(f"  ANTES: {texto[:150]}...")
        nuevo_texto = texto.replace("es de (Indicar si es denunciante, DENUNCIADO1)", "es de ")
        p.text = nuevo_texto
        print(f"  DESPUÉS: {nuevo_texto[:150]}...")
        cambios_denunciado.append("Eliminado texto entre paréntesis en PRIMERO")
        print()
    
    # Modificación 2: Agregar individualización del denunciante en SEGUNDO
    if "iniciada por" in texto and "hechos que se investigan" in texto:
        print(f"✓ Párrafo {i} - Texto 'iniciada por' encontrado")
        print(f"  ANTES: {texto[:150]}...")
        nuevo_texto = texto.replace("iniciada por", "iniciada por {{Nombre_Denunciante}}, RUT {{RUT_Denunciante}},")
        p.text = nuevo_texto
        print(f"  DESPUÉS: {nuevo_texto[:150]}...")
        cambios_denunciado.append("Agregada individualización del denunciante después de 'iniciada por'")
        print()

doc_denunciado.save(ruta_denunciado)
print(f"✅ Documento DENUNCIADO guardado - {len(cambios_denunciado)} cambios")
print()

# TAREA 3: TESTIGO
print("TAREA 3: DECLARACIÓN JURADA - TESTIGO")
print("-" * 80)

ruta_testigo = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\CONFIDENCIALIDAD\TESTIGO\DECLARACIÓN JURADA SIMPLE DE CONFIDENCIALIDAD TESTIGO.docx"

doc_testigo = Document(ruta_testigo)
cambios_testigo = []

for i, p in enumerate(doc_testigo.paragraphs):
    texto = p.text
    
    # Modificación 1: Eliminar texto entre paréntesis en PRIMERO
    if "es de (Indicar cargo o función)" in texto:
        print(f"✓ Párrafo {i} - Cláusula PRIMERO encontrada")
        print(f"  ANTES: {texto[:150]}...")
        nuevo_texto = texto.replace("es de (Indicar cargo o función)", "es de ")
        p.text = nuevo_texto
        print(f"  DESPUÉS: {nuevo_texto[:150]}...")
        cambios_testigo.append("Eliminado texto entre paréntesis en PRIMERO")
        print()
    
    # Modificación 2: Agregar individualización del denunciante en SEGUNDO
    if "a raíz de la denuncia presentada" in texto:
        print(f"✓ Párrafo {i} - Texto 'a raíz de la denuncia presentada' encontrado")
        print(f"  ANTES: {texto[:150]}...")
        nuevo_texto = texto.replace(
            "a raíz de la denuncia presentada",
            "a raíz de la denuncia presentada por {{Nombre_Denunciante}}, RUT {{RUT_Denunciante}},"
        )
        p.text = nuevo_texto
        print(f"  DESPUÉS: {nuevo_texto[:150]}...")
        cambios_testigo.append("Agregada individualización del denunciante después de 'a raíz de la denuncia presentada'")
        print()

doc_testigo.save(ruta_testigo)
print(f"✅ Documento TESTIGO guardado - {len(cambios_testigo)} cambios")
print()

# RESUMEN
print("=" * 80)
print("RESUMEN DE MODIFICACIONES")
print("=" * 80)
print(f"CANAL: {len(cambios_canal)} cambios")
for cambio in cambios_canal:
    print(f"  - {cambio}")
print()
print(f"DENUNCIADO: {len(cambios_denunciado)} cambios")
for cambio in cambios_denunciado:
    print(f"  - {cambio}")
print()
print(f"TESTIGO: {len(cambios_testigo)} cambios")
for cambio in cambios_testigo:
    print(f"  - {cambio}")
print()
print("=" * 80)
print("PROCESO COMPLETADO")
print("=" * 80)

input("\nPresiona ENTER para salir...")
