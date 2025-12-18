"""
Script para corregir los nombres de investigadores en comunicación presencial
"""
import sys
import glob
from docx import Document
import re

sys.stdout.reconfigure(encoding='utf-8')

# Buscar archivos presenciales
patron_presencial = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIADO\*PRESENCIAL*.docx"
archivos_presencial = glob.glob(patron_presencial)

print("=" * 80)
print("CORRIGIENDO NOMBRES DE INVESTIGADORES EN COMUNICACIÓN PRESENCIAL")
print("=" * 80)
print()

for archivo in archivos_presencial:
    nombre = archivo.split('\\')[-1]
    print(f"Procesando: {nombre}")
    
    try:
        doc = Document(archivo)
        modificado = False
        
        # Buscar y corregir el párrafo con los investigadores
        for i, parrafo in enumerate(doc.paragraphs):
            texto_original = parrafo.text
            
            # Buscar el párrafo con "fiscales investigadores"
            if 'fiscales investigadores a los señores:' in texto_original:
                print(f"  Párrafo {i+1} encontrado")
                print(f"  ANTES: {texto_original[:150]}...")
                
                # Reemplazar las líneas en blanco con los marcadores correctos
                patron_viejo = r'a los señores:\s*_{15,},\s*_{15,}\s+y\s+_{15,},\s*quienes suscriben este correo'
                patron_nuevo = 'a los señores: {{Nombre_Investigador_1}}, {{Nombre_Investigador_2}} y {{Nombre_Investigador_3}}, quienes suscriben este correo'
                
                nuevo_texto = re.sub(patron_viejo, patron_nuevo, texto_original)
                
                # Si no funcionó el patrón, intentar otro más simple
                if nuevo_texto == texto_original:
                    # Buscar cualquier patrón de líneas en blanco
                    nuevo_texto = texto_original.replace(
                        '____________________, ____________________ y ____________________, quienes suscriben este correo',
                        '{{Nombre_Investigador_1}}, {{Nombre_Investigador_2}} y {{Nombre_Investigador_3}}, quienes suscriben este correo'
                    )
                
                # Actualizar el texto del párrafo
                parrafo.text = nuevo_texto
                
                print(f"  DESPUÉS: {nuevo_texto[:150]}...")
                modificado = True
                break
        
        if modificado:
            # Guardar el documento
            doc.save(archivo)
            print(f"  ✅ Documento guardado correctamente")
        else:
            print(f"  ⚠️ No se encontró el párrafo a modificar")
    
    except Exception as e:
        print(f"  ❌ ERROR: {e}")
        import traceback
        traceback.print_exc()
    
    print()

print("=" * 80)
print("PROCESO COMPLETADO")
print("=" * 80)
print()
print("CAMBIOS REALIZADOS:")
print("✅ Nombres de investigadores individualizados:")
print("   - {{Nombre_Investigador_1}}")
print("   - {{Nombre_Investigador_2}}")
print("   - {{Nombre_Investigador_3}}")

input("\nPresiona ENTER para salir...")
