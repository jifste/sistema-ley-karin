"""
Script para modificar la plantilla ACTA DE AUDIENCIA DE RATIFICACIÓN DE DENUNCIA Y OFRECIMIENTO DE PRUEBA
Reemplaza las líneas en blanco con marcadores del sistema basándome en el contexto semántico
"""
import sys
from docx import Document
import re

sys.stdout.reconfigure(encoding='utf-8')

# Ruta de la plantilla
plantilla = r"plantillas\SEGUNDA ETAPA\AUDIENCIA DENUNCIANTE\ACTA DE AUDIENCIA DE RATIFICACIÓN DE DENUNCIA Y OFRECIMIENTO DE PRUEBA.docx"

print("=" * 80)
print("MODIFICANDO: ACTA DE AUDIENCIA DE RATIFICACIÓN")
print("=" * 80)

try:
    doc = Document(plantilla)
    cambios_realizados = 0
    
    # Procesar todos los párrafos
    for i, parrafo in enumerate(doc.paragraphs):
        texto_original = parrafo.text
        texto_nuevo = texto_original
        
        # Buscar el párrafo que contiene "comparece ante la Comisión Investigadora"
        if "comparece ante la Comisión Investigadora" in texto_nuevo:
            print(f"\n📍 Encontrado párrafo de comparecencia (Párrafo {i})")
            print(f"Texto original: {texto_original[:200]}...")
            
            # PARTE 1: Reemplazar datos del DENUNCIANTE (quien comparece)
            # Patrón: "don ____________________," (primera aparición después de "comparece")
            # Buscar el primer conjunto de guiones bajos después de "comparece ante la Comisión"
            patron_nombre_denunciante = r'(comparece ante la Comisión Investigadora[^,]+, don\s+)_{4,}(,)'
            if re.search(patron_nombre_denunciante, texto_nuevo):
                texto_nuevo = re.sub(patron_nombre_denunciante, r'\1{{Nombre_Denunciante}}\2', texto_nuevo)
                print(f"  ✓ Reemplazado nombre del denunciante (quien comparece)")
                cambios_realizados += 1
            
            # Patrón: "cédula de identidad N° ____________________," (primera aparición)
            patron_rut_denunciante = r'(comparece[^,]+, don[^,]+, cédula de identidad N°\s+)_{4,}(,)'
            if re.search(patron_rut_denunciante, texto_nuevo):
                texto_nuevo = re.sub(patron_rut_denunciante, r'\1{{RUT_Denunciante}}\2', texto_nuevo)
                print(f"  ✓ Reemplazado RUT del denunciante")
                cambios_realizados += 1
            
            # Patrón: "funcionario con cargo ____________________," (primera aparición)
            patron_cargo_denunciante = r'(cédula de identidad N°[^,]+, funcionario con cargo\s+)_{4,}(,)'
            if re.search(patron_cargo_denunciante, texto_nuevo):
                texto_nuevo = re.sub(patron_cargo_denunciante, r'\1{{Cargo_Denunciante}}\2', texto_nuevo)
                print(f"  ✓ Reemplazado cargo del denunciante")
                cambios_realizados += 1
            
            # Patrón: "correo electrónico ____________________," (primera aparición antes de "en el marco")
            patron_correo_denunciante = r'(funcionario con cargo[^,]+, correo electrónico\s+)_{4,}(,\s+en el marco)'
            if re.search(patron_correo_denunciante, texto_nuevo):
                texto_nuevo = re.sub(patron_correo_denunciante, r'\1{{Correo_Denunciante}}\2', texto_nuevo)
                print(f"  ✓ Reemplazado correo del denunciante")
                cambios_realizados += 1
            
            # PARTE 2: Reemplazar datos del DENUNCIADO (contra quien se interpuso la denuncia)
            # Patrón: "en contra de don ____________________,"
            patron_nombre_denunciado = r'(en contra de don\s+)_{4,}(,)'
            if re.search(patron_nombre_denunciado, texto_nuevo):
                texto_nuevo = re.sub(patron_nombre_denunciado, r'\1{{Nombre_Denunciado}}\2', texto_nuevo)
                print(f"  ✓ Reemplazado nombre del denunciado (contra quien se denuncia)")
                cambios_realizados += 1
            
            # Patrón: "cédula de identidad N° ____________________," (segunda aparición, después de "en contra de")
            patron_rut_denunciado = r'(en contra de don[^,]+, cédula de identidad N°\s+)_{4,}(,)'
            if re.search(patron_rut_denunciado, texto_nuevo):
                texto_nuevo = re.sub(patron_rut_denunciado, r'\1{{RUT_Denunciado}}\2', texto_nuevo)
                print(f"  ✓ Reemplazado RUT del denunciado")
                cambios_realizados += 1
            
            # Patrón: "funcionario con cargo de ____________________," (después de "en contra de")
            patron_cargo_denunciado = r'(en contra de don[^,]+, cédula de identidad N°[^,]+, funcionario con cargo de\s+)_{4,}(,)'
            if re.search(patron_cargo_denunciado, texto_nuevo):
                texto_nuevo = re.sub(patron_cargo_denunciado, r'\1{{Cargo_Denunciado}}\2', texto_nuevo)
                print(f"  ✓ Reemplazado cargo del denunciado")
                cambios_realizados += 1
            
            # Patrón: "correo electrónico ____________________." (segunda aparición, al final)
            patron_correo_denunciado = r'(funcionario con cargo de[^,]+, correo electrónico\s+)_{4,}(\.)' 
            if re.search(patron_correo_denunciado, texto_nuevo):
                texto_nuevo = re.sub(patron_correo_denunciado, r'\1{{Correo_Denunciado}}\2', texto_nuevo)
                print(f"  ✓ Reemplazado correo del denunciado")
                cambios_realizados += 1
            
            # Reemplazar el tipo de acoso
            patron_tipo_acoso = r'(su denuncia por\s+)_{4,}(\s+en contra de)'
            if re.search(patron_tipo_acoso, texto_nuevo):
                texto_nuevo = re.sub(patron_tipo_acoso, r'\1{{Tipo_Acoso}}\2', texto_nuevo)
                print(f"  ✓ Reemplazado tipo de acoso")
                cambios_realizados += 1
            
            # IMPORTANTE: Eliminar guiones bajos residuales que puedan quedar después de los datos
            # Esto evita que aparezcan "_" después de los datos reemplazados
            texto_nuevo = re.sub(r'({{[^}]+}})\s*_{4,}', r'\1', texto_nuevo)
            print(f"  ✓ Limpiados guiones bajos residuales")
        
        # Aplicar cambios si hubo modificaciones
        if texto_nuevo != texto_original:
            parrafo.text = texto_nuevo
            print(f"\n✅ Párrafo {i} modificado exitosamente")
    
    # Guardar el documento modificado
    doc.save(plantilla)
    
    print("\n" + "=" * 80)
    print(f"✅ COMPLETADO: {cambios_realizados} cambios realizados")
    print("=" * 80)
    print("\n💡 Los marcadores agregados son:")
    print("   - {{Nombre_Denunciante}} (quien comparece)")
    print("   - {{RUT_Denunciante}}")
    print("   - {{Cargo_Denunciante}}")
    print("   - {{Correo_Denunciante}}")
    print("   - {{Tipo_Acoso}}")
    print("   - {{Nombre_Denunciado}} (contra quien se denuncia)")
    print("   - {{RUT_Denunciado}}")
    print("   - {{Cargo_Denunciado}}")
    print("   - {{Correo_Denunciado}}")
    
except Exception as e:
    print(f"\n❌ ERROR: {e}")
    import traceback
    traceback.print_exc()

input("\nPresiona ENTER para salir...")
