"""
Script para modificar el documento de medidas de resguardo
- Agregar campos de individualización completos
- Cambiar alineación de JUSTIFY a LEFT
"""
import os
import sys
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Configurar encoding para Windows
sys.stdout.reconfigure(encoding='utf-8')

# Buscar el archivo
carpeta = r"plantillas\PRIMERA ETAPA\MEDIDAS DE RESGUARDO"
archivos = os.listdir(carpeta)

for archivo in archivos:
    if archivo.endswith('.docx') and not archivo.startswith('~$'):
        ruta_completa = os.path.join(carpeta, archivo)
        print(f"Modificando: {ruta_completa}\n")
        
        # Abrir documento
        doc = Document(ruta_completa)
        
        # 1. CAMBIAR ALINEACIÓN DE JUSTIFY A LEFT
        print("Cambiando alineación de párrafos...")
        for i, parrafo in enumerate(doc.paragraphs):
            # No cambiar los títulos centrados
            if parrafo.alignment == WD_ALIGN_PARAGRAPH.CENTER:
                continue
            # Cambiar JUSTIFY a LEFT
            if parrafo.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                parrafo.alignment = WD_ALIGN_PARAGRAPH.LEFT
                print(f"  Párrafo {i}: JUSTIFY → LEFT")
        
        # 2. ACTUALIZAR CONTENIDO DEL PÁRRAFO DE ENCABEZADO
        print("\nActualizando contenido del párrafo de encabezado...")
        
        # Texto nuevo con marcadores
        texto_nuevo = (
            "En {{Ciudad}}, a {{Fecha_Actual}}, entre {{Nombre_Empresa}}, Rut {{RUT_Empresa}}, "
            "con domicilio en {{Direccion_Empresa}}, comuna de {{Comuna_Empresa}}, representada por "
            "{{Nombre_Representante}}, Rut: {{RUT_Representante}}, correo electrónico {{Correo_Empresa}} "
            "por una parte y de aquí en adelante \"el empleador\", y {{Nombre_Denunciante}}, "
            "RUT: {{RUT_Denunciante}}, de nacionalidad {{Nacionalidad_Denunciante}}, correo electrónico "
            "{{Correo_Denunciante}}, domiciliado en {{Domicilio_Denunciante}}, comuna de {{Comuna_Denunciante}}, "
            "en adelante, \"el trabajador\"; se estableció lo siguiente:"
        )
        
        # Buscar el párrafo que contiene "En Punta Arenas, a __"
        for i, parrafo in enumerate(doc.paragraphs):
            if "En Punta Arenas, a __" in parrafo.text or "entre ____________________" in parrafo.text:
                print(f"  Encontrado párrafo {i}")
                print(f"  Texto original: {parrafo.text[:100]}...")
                
                # Preservar el formato del primer run
                if parrafo.runs:
                    formato_original = parrafo.runs[0]
                    fuente = formato_original.font.name
                    tamano = formato_original.font.size
                    
                    # Limpiar el párrafo
                    parrafo.clear()
                    
                    # Agregar el nuevo texto con el formato original
                    run = parrafo.add_run(texto_nuevo)
                    run.font.name = fuente if fuente else 'Times New Roman'
                    if tamano:
                        run.font.size = tamano
                    
                    # Asegurar alineación izquierda
                    parrafo.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    
                    print(f"  Texto actualizado con {len(texto_nuevo)} caracteres")
                    print(f"  Fuente: {run.font.name}")
                break
        
        # 3. GUARDAR DOCUMENTO MODIFICADO
        # Crear backup del original
        backup_path = ruta_completa.replace('.docx', '_BACKUP.docx')
        if not os.path.exists(backup_path):
            import shutil
            shutil.copy2(ruta_completa, backup_path)
            print(f"\nBackup creado: {backup_path}")
        
        # Guardar modificado
        doc.save(ruta_completa)
        print(f"\nDocumento guardado: {ruta_completa}")
        print("\n✅ Modificación completada!")
