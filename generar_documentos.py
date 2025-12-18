"""
Generador de Documentos Ley Karin
Sistema simple que lee datos de JSON y genera documentos Word
"""

import os
import sys
import json
import re
from docx import Document
from docx2pdf import convert
from datetime import datetime

# Configurar encoding para evitar errores con caracteres especiales
sys.stdout.reconfigure(encoding='utf-8')


def cargar_datos():
    """Carga los datos del caso desde el archivo JSON"""
    if not os.path.exists("datos_caso.json"):
        print("ERROR: No se encontró el archivo datos_caso.json")
        print("Por favor, llena el formulario HTML primero.")
        return None
    
    with open("datos_caso.json", "r", encoding="utf-8") as f:
        return json.load(f)

def reemplazar_en_parrafo(parrafo, datos):
    """Reemplaza marcadores de posición en un párrafo usando REGEX inteligente"""
    texto_original = parrafo.text
    texto_nuevo = texto_original
    
    # ESTRATEGIA: Buscar patrones con contexto y reemplazar las líneas en blanco
    
    # Patrón 1: "palabra ____" -> "palabra VALOR"
    # Ejemplo: "funcionario ____" -> "funcionario Juan Pérez"
    texto_nuevo = re.sub(
        r'funcionario\s+_{4,}',
        f"funcionario {datos.get('Nombre_Denunciante', '')}",
        texto_nuevo
    )
    
    # Patrón 2: "domiciliado en ____" -> "domiciliado en DIRECCION"
    texto_nuevo = re.sub(
        r'domiciliado en\s+_{4,}',
        f"domiciliado en {datos.get('Domicilio_Denunciante', '')}",
        texto_nuevo
    )
    
    # Patrón 3: "ciudad de ____" -> "ciudad de CIUDAD"
    texto_nuevo = re.sub(
        r'ciudad de\s+_{4,}',
        f"ciudad de {datos.get('Comuna_Denunciante', datos.get('Ciudad', 'Punta Arenas'))}",
        texto_nuevo
    )
    
    # Patrón 4: "región de ____" -> "región de REGION"
    texto_nuevo = re.sub(
        r'región de\s+_{4,}',
        f"región de {datos.get('Region', 'Magallanes')}",
        texto_nuevo
    )
    
    # Reemplazos específicos adicionales
    reemplazos = {
        # Fechas
        "__ de _________ de 2025": datos.get("Fecha_Actual", ""),
        "____:____ Hrs": datos.get("Hora_Audiencia", "10:00") + " Hrs",
        ":00 Hrs": datos.get("Hora_Audiencia", "10:00") + " Hrs",
        
        # Denunciante
        "Yo, ____________________": f"Yo, {datos.get('Nombre_Denunciante', '')}",
        "Yo, __________________": f"Yo, {datos.get('Nombre_Denunciante', '')}",
        "de nacionalidad ____________________": f"de nacionalidad {datos.get('Nacionalidad_Denunciante', '')}",
        "de nacionalidad __________________": f"de nacionalidad {datos.get('Nacionalidad_Denunciante', '')}",
        "cédula de identidad N° ____________________": f"cédula de identidad N° {datos.get('RUT_Denunciante', '')}",
        "cédula de identidad N° __________________": f"cédula de identidad N° {datos.get('RUT_Denunciante', '')}",
        "con domicilio en ____________________": f"con domicilio en {datos.get('Domicilio_Denunciante', '')}",
        "con domicilio en __________________": f"con domicilio en {datos.get('Domicilio_Denunciante', '')}",
        "correo electrónico ____________________": f"correo electrónico {datos.get('Correo_Denunciante', '')}",
        "correo electrónico __________________": f"correo electrónico {datos.get('Correo_Denunciante', '')}",
        "y teléfono ____________________": f"y teléfono {datos.get('Telefono_Denunciante', '')}",
        "y teléfono __________________": f"y teléfono {datos.get('Telefono_Denunciante', '')}",
        "funcionario con cargo ____________________": f"funcionario con cargo {datos.get('Cargo_Denunciante', '')}",
        "funcionario con cargo de ____________________": f"funcionario con cargo de {datos.get('Cargo_Denunciante', '')}",
        "funcionario con cargo __________________": f"funcionario con cargo {datos.get('Cargo_Denunciante', '')}",
        "funcionario con cargo de __________________": f"funcionario con cargo de {datos.get('Cargo_Denunciante', '')}",
        
        # Empresa
        "la empresa ____________________": f"la empresa {datos.get('Nombre_Empresa', '')}",
        "la empresa __________________": f"la empresa {datos.get('Nombre_Empresa', '')}",
        "RUT ____________________": f"RUT {datos.get('RUT_Empresa', '')}",
        "RUT __________________": f"RUT {datos.get('RUT_Empresa', '')}",
        "Constructora Vilicic S.A.": datos.get('Nombre_Empresa', 'Constructora Vilicic S.A.'),
        
        # Denunciado
        "denunciado/a, testigo u otro": datos.get('Nombre_Denunciado', ''),
        "don ____________________": f"don {datos.get('Nombre_Denunciado', '')}",
        "don __________________": f"don {datos.get('Nombre_Denunciado', '')}",
        
        # Lugar
        "En Punta Arenas, a": f"En {datos.get('Ciudad', 'Punta Arenas')}, a",
        
        # Investigador
        "Comisión Investigadora de ____________________": f"Comisión Investigadora de {datos.get('Nombre_Investigador', datos.get('Nombre_Empresa', ''))}",
    }
    
    # NUEVO: Reemplazar marcadores {{variable}} para el documento de medidas de resguardo
    marcadores = {
        '{{Ciudad}}': datos.get('Ciudad', 'Punta Arenas'),
        '{{Fecha_Actual}}': datos.get('Fecha_Actual', ''),
        '{{Fecha_Denuncia}}': datos.get('Fecha_Actual', ''),  # Usar Fecha_Actual como Fecha_Denuncia
        '{{Nombre_Empresa}}': datos.get('Nombre_Empresa', ''),
        '{{RUT_Empresa}}': datos.get('RUT_Empresa', ''),
        '{{Direccion_Empresa}}': datos.get('Direccion_Empresa', ''),
        '{{Comuna_Empresa}}': datos.get('Comuna_Empresa', ''),
        '{{Nombre_Representante}}': datos.get('Nombre_Representante', ''),
        '{{RUT_Representante}}': datos.get('RUT_Representante', ''),
        '{{Correo_Empresa}}': datos.get('Correo_Empresa', ''),
        '{{Nombre_Denunciante}}': datos.get('Nombre_Denunciante', ''),
        '{{RUT_Denunciante}}': datos.get('RUT_Denunciante', ''),
        '{{Nacionalidad_Denunciante}}': datos.get('Nacionalidad_Denunciante', ''),
        '{{Correo_Denunciante}}': datos.get('Correo_Denunciante', ''),
        '{{Domicilio_Denunciante}}': datos.get('Domicilio_Denunciante', ''),
        '{{Comuna_Denunciante}}': datos.get('Comuna_Denunciante', ''),
        '{{Cargo_Denunciante}}': datos.get('Cargo_Denunciante', ''),
        '{{Telefono_Denunciante}}': datos.get('Telefono_Denunciante', ''),
        '{{Nombre_Denunciado}}': datos.get('Nombre_Denunciado', ''),
        '{{RUT_Denunciado}}': datos.get('RUT_Denunciado', ''),
        '{{Cargo_Denunciado}}': datos.get('Cargo_Denunciado', ''),
        '{{Correo_Denunciado}}': datos.get('Correo_Denunciado', ''),
        '{{Nacionalidad_Denunciado}}': datos.get('Nacionalidad_Denunciado', ''),
        '{{Domicilio_Denunciado}}': datos.get('Domicilio_Denunciado', ''),
        '{{Comuna_Denunciado}}': datos.get('Comuna_Denunciado', ''),
        '{{Telefono_Denunciado}}': datos.get('Telefono_Denunciado', ''),
        '{{Tipo_Acoso}}': datos.get('Tipo_Acoso', ''),
        '{{Fecha_Audiencia}}': datos.get('Fecha_Audiencia', ''),
        '{{Hora_Audiencia}}': datos.get('Hora_Audiencia', '10:00'),
        '{{Nombre_Investigador_1}}': datos.get('Nombre_Investigador_1', ''),
        '{{RUT_Investigador_1}}': datos.get('RUT_Investigador_1', ''),
        '{{Nombre_Investigador_2}}': datos.get('Nombre_Investigador_2', ''),
        '{{RUT_Investigador_2}}': datos.get('RUT_Investigador_2', ''),
        '{{Nombre_Investigador_3}}': datos.get('Nombre_Investigador_3', ''),
        '{{RUT_Investigador_3}}': datos.get('RUT_Investigador_3', ''),
        '{{Link_Meet}}': datos.get('Link_Meet', ''),
        '{{Region}}': datos.get('Region', 'Magallanes'),
    }
    
    # Aplicar reemplazos de marcadores primero
    for marcador, valor in marcadores.items():
        if marcador in texto_nuevo:
            texto_nuevo = texto_nuevo.replace(marcador, valor)
    
    # Aplicar reemplazos del diccionario
    for patron, valor in reemplazos.items():
        if patron in texto_nuevo:
            texto_nuevo = texto_nuevo.replace(patron, valor)
    
    # ÚLTIMO PASO: Limpiar líneas en blanco residuales SOLO si quedaron
    # Esto solo afecta líneas que NO se pudieron reemplazar
    texto_nuevo = re.sub(r'_{4,}', '', texto_nuevo)
    
    # Limpiar espacios múltiples
    texto_nuevo = re.sub(r'\s{2,}', ' ', texto_nuevo)
    
    # Si el texto cambió, actualizar el párrafo
    if texto_nuevo != texto_original:
        parrafo.text = texto_nuevo
        return True
    return False

def procesar_documento(ruta_plantilla, datos, carpeta_salida):
    """Procesa un documento Word y reemplaza los campos"""
    try:
        # Abrir documento
        doc = Document(ruta_plantilla)
        
        # Procesar párrafos
        cambios = 0
        for parrafo in doc.paragraphs:
            if reemplazar_en_parrafo(parrafo, datos):
                cambios += 1
        
        # Procesar tablas
        for tabla in doc.tables:
            for fila in tabla.rows:
                for celda in fila.cells:
                    for parrafo in celda.paragraphs:
                        if reemplazar_en_parrafo(parrafo, datos):
                            cambios += 1
        
        # Guardar documento
        nombre_archivo = os.path.basename(ruta_plantilla)
        nombre_salida = f"{os.path.splitext(nombre_archivo)[0]}_{datos.get('ID_Caso', 'CASO')}.docx"
        ruta_salida = os.path.join(carpeta_salida, nombre_salida)
        
        doc.save(ruta_salida)
        return True, cambios
        
    except Exception as e:
        return False, str(e)

def generar_todos_los_documentos():
    """Función principal"""
    print("="*70)
    print("  GENERADOR DE DOCUMENTOS LEY KARIN")
    print("="*70)
    print()
    
    # 1. Cargar datos
    print("[1/4] Cargando datos del caso...")
    datos = cargar_datos()
    if not datos:
        return
    
    print(f"  ID Caso: {datos.get('ID_Caso', 'N/A')}")
    print(f"  Denunciante: {datos.get('Nombre_Denunciante', 'N/A')}")
    print()
    
    # 2. Buscar plantillas
    print("[2/4] Buscando plantillas...")
    plantillas = []
    for root, dirs, files in os.walk("plantillas"):
        for file in files:
            if file.endswith(".docx") and not file.startswith("~$"):
                plantillas.append(os.path.join(root, file))
    
    print(f"  Encontradas: {len(plantillas)} plantillas")
    print()
    
    # 3. Crear carpeta de salida
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    carpeta_salida = f"Documentos_{datos.get('ID_Caso', 'CASO')}_{timestamp}"
    os.makedirs(carpeta_salida, exist_ok=True)
    print(f"  Carpeta: {carpeta_salida}")
    print()
    
    # 4. Procesar cada plantilla
    print("[3/4] Generando documentos...")
    exitosos = 0
    fallidos = 0
    
    for i, plantilla in enumerate(plantillas, 1):
        nombre = os.path.basename(plantilla)
        exito, resultado = procesar_documento(plantilla, datos, carpeta_salida)
        
        if exito:
            print(f"  [{i}/{len(plantillas)}] OK {nombre} ({resultado} cambios)")
            exitosos += 1
        else:
            print(f"  [{i}/{len(plantillas)}] ERROR {nombre} - {resultado}")
            fallidos += 1
    
    print()
    print("[4/4] Convirtiendo a PDF...")
    try:
        convert(carpeta_salida)
        print("  Conversion completada")
    except Exception as e:
        print(f"  Advertencia: {e}")
    
    # Resumen
    print()
    print("="*70)
    print("  RESUMEN")
    print("="*70)
    print(f"  Exitosos: {exitosos}")
    print(f"  Fallidos: {fallidos}")
    print(f"  Total: {len(plantillas)}")
    print()
    print(f"  Carpeta: {os.path.abspath(carpeta_salida)}")
    print("="*70)
    
    # Abrir carpeta
    try:
        os.startfile(os.path.abspath(carpeta_salida))
    except:
        pass

if __name__ == "__main__":
    try:
        generar_todos_los_documentos()
    except Exception as e:
        print(f"\nERROR FATAL: {e}")
        import traceback
        traceback.print_exc()
    
    input("\nPresiona ENTER para salir...")
