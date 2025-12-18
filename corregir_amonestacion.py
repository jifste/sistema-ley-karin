"""
Script para corregir la individualización en la plantilla de AMONESTACIÓN
"""
import sys
import glob
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

# Buscar archivos
patron = r"C:\Users\Usuario\.gemini\antigravity\scratch\ley_karin_final\plantillas\SEGUNDA ETAPA\AMONESTACION\*.docx"
archivos = glob.glob(patron)

print("=" * 80)
print("CORRIGIENDO PLANTILLA DE AMONESTACIÓN")
print("=" * 80)
print()

# Procesar ambos archivos (principal y backup)
for archivo in archivos:
    nombre = archivo.split('\\')[-1]
    print(f"Procesando: {nombre}")
    
    try:
        doc = Document(archivo)
        
        modificado = False
        
        # Buscar y corregir el párrafo con la individualización
        for i, parrafo in enumerate(doc.paragraphs):
            texto_original = parrafo.text
            
            # Identificar el párrafo correcto
            if 'funcionario' in texto_original and 'cédula de identidad' in texto_original:
                print(f"  Párrafo {i+1} encontrado")
                print(f"  ANTES: {texto_original[:100]}...")
                
                # Nueva estructura correcta
                nuevo_texto = "{{Nombre_Denunciante}}, funcionario {{Cargo_Denunciante}}, cédula de identidad N° {{RUT_Denunciante}}, domiciliado en {{Domicilio_Denunciante}}, ciudad de {{Ciudad}}, región de {{Region}}, se le señala que:"
                
                # Reemplazar el texto completo del párrafo
                parrafo.text = nuevo_texto
                
                print(f"  DESPUÉS: {nuevo_texto}")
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
print("✅ Nombre del denunciante al inicio")
print("✅ Cargo del funcionario")
print("✅ Cédula de identidad (sin guion bajo residual)")
print("✅ Domicilio")
print("✅ Ciudad")
print("✅ Región")

input("\nPresiona ENTER para salir...")
