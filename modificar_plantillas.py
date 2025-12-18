"""
Script para modificar las 7 plantillas de documentos
Reemplaza líneas en blanco con marcadores {{Variable}}
"""
import sys
from docx import Document
import shutil
import os

sys.stdout.reconfigure(encoding='utf-8')

# Definir las plantillas a modificar
plantillas = [
    {
        'ruta': r"plantillas\SEGUNDA ETAPA\AMONESTACION\AMONESTACION.docx",
        'nombre': 'AMONESTACION',
        'reemplazos': [
            ('__ de _________ de 2025', '{{Fecha_Actual}}'),
            ('Estimado ____________________,', 'Estimado {{Nombre_Denunciado}},'),
            ('RUT ____________________', 'RUT {{RUT_Denunciado}}'),
            ('cargo ____________________', 'cargo {{Cargo_Denunciado}}'),
        ]
    },
    {
        'ruta': r"plantillas\PRIMERA ETAPA\NOTI PR\Aviso de Inicio de Investigación PR.docx",
        'nombre': 'Aviso PR',
        'reemplazos': [
            ('Punta Arenas', '{{Ciudad}}'),
            ('__ de _________ de 2025', '{{Fecha_Actual}}'),
            ('__ de ___________ de 2025', '{{Fecha_Actual}}'),
        ]
    },
    {
        'ruta': r"plantillas\PRIMERA ETAPA\NOTI RRHH\Aviso de Inicio de Investigación RRHH.docx",
        'nombre': 'Aviso RRHH',
        'reemplazos': [
            ('Punta Arenas', '{{Ciudad}}'),
            ('__ de _________ de 2025', '{{Fecha_Actual}}'),
            ('__ de ___________ de 2025', '{{Fecha_Actual}}'),
        ]
    },
    {
        'ruta': r"plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIADO\COMUNICACIÓN INICIO DE INVESTIGACION PRESENCIAL.docx",
        'nombre': 'Comunicación Presencial Denunciado',
        'reemplazos': [
            ('Punta Arenas', '{{Ciudad}}'),
            ('___ de ___________ de 2025', '{{Fecha_Actual}}'),
            ('Estimado ____________________,', 'Estimado {{Nombre_Denunciado}},'),
            ('investigación por ____________________,', 'investigación por {{Tipo_Acoso}},'),
            ('en su contra por ____________________.', 'en su contra por {{Nombre_Denunciante}}.'),
            ('señores: ____________________, ____________________ y ____________________.', 
             'señores: {{Nombre_Investigador_1}}, {{Nombre_Investigador_2}} y {{Nombre_Investigador_3}}.'),
            ('el día __ de ____________ de 2025', 'el día {{Fecha_Audiencia}}'),
            ('a las ___:___ horas', 'a las {{Hora_Audiencia}} horas'),
        ]
    },
    {
        'ruta': r"plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIADO\COMUNICACIÓN INICIO DE INVESTIGACION TELEMATICA.docx",
        'nombre': 'Comunicación Telemática Denunciado',
        'reemplazos': [
            ('Punta Arenas', '{{Ciudad}}'),
            ('___ de ___________ de 2025', '{{Fecha_Actual}}'),
            ('Estimado ____________________,', 'Estimado {{Nombre_Denunciado}},'),
            ('investigación por ____________________,', 'investigación por {{Tipo_Acoso}},'),
            ('en su contra por ____________________.', 'en su contra por {{Nombre_Denunciante}}.'),
            ('señores: ____________________, ____________________ y ____________________.', 
             'señores: {{Nombre_Investigador_1}}, {{Nombre_Investigador_2}} y {{Nombre_Investigador_3}}.'),
            ('el día __ de ____________ de 2025', 'el día {{Fecha_Audiencia}}'),
            ('a las ___:___ horas', 'a las {{Hora_Audiencia}} horas'),
        ]
    },
    {
        'ruta': r"plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIANTE\NOTIFICACION INICIO MAS CITACION PRESENCIAL DENUNCIANTE.docx",
        'nombre': 'Notificación Presencial Denunciante',
        'reemplazos': [
            ('Punta Arenas', '{{Ciudad}}'),
            ('__ de _________ de 2025', '{{Fecha_Actual}}'),
            ('Estimado ____________________,', 'Estimado {{Nombre_Denunciante}},'),
            ('acoso ____________________,', 'acoso {{Tipo_Acoso}},'),
            ('en contra de ____________________.', 'en contra de {{Nombre_Denunciado}}.'),
            ('señores: ____________________, ____________________  y ____________________.', 
             'señores: {{Nombre_Investigador_1}}, {{Nombre_Investigador_2}} y {{Nombre_Investigador_3}}.'),
            ('el día __ de _______________ de 2025', 'el día {{Fecha_Audiencia}}'),
            ('a las ___:___ horas', 'a las {{Hora_Audiencia}} horas'),
            ('sitio N° 21 de Constructora Vilicic S.A., Punta Arenas', '{{Direccion_Empresa}}, {{Ciudad}}'),
        ]
    },
    {
        'ruta': r"plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIANTE\NOTIFICACION INICIO MAS CITACION TELEMATICA DENUNCIANTE.docx",
        'nombre': 'Notificación Telemática Denunciante',
        'reemplazos': [
            ('Punta Arenas', '{{Ciudad}}'),
            ('__ de ______ de 2025', '{{Fecha_Actual}}'),
            ('Estimado ____________________,', 'Estimado {{Nombre_Denunciante}},'),
            ('acoso ____________________,', 'acoso {{Tipo_Acoso}},'),
            ('en contra de ____________________.', 'en contra de {{Nombre_Denunciado}}.'),
            ('señores: ____________________, ____________________  y ____________________.', 
             'señores: {{Nombre_Investigador_1}}, {{Nombre_Investigador_2}} y {{Nombre_Investigador_3}}.'),
            ('el día __ de __ de 2025', 'el día {{Fecha_Audiencia}}'),
            ('a las __:__ horas', 'a las {{Hora_Audiencia}} horas'),
            ('link de la plataforma: ____________________.', 'link de la plataforma: {{Link_Meet}}.'),
        ]
    },
]

def modificar_plantilla(config):
    """Modifica una plantilla reemplazando texto"""
    ruta = config['ruta']
    nombre = config['nombre']
    reemplazos = config['reemplazos']
    
    print(f"\n{'='*80}")
    print(f"Procesando: {nombre}")
    print(f"{'='*80}")
    
    # Crear backup
    backup_ruta = ruta.replace('.docx', '_BACKUP_ORIGINAL.docx')
    if not os.path.exists(backup_ruta):
        shutil.copy(ruta, backup_ruta)
        print(f"✅ Backup creado: {backup_ruta}")
    else:
        print(f"ℹ️  Backup ya existe: {backup_ruta}")
    
    try:
        # Abrir documento
        doc = Document(ruta)
        cambios_totales = 0
        
        # Procesar párrafos
        for parrafo in doc.paragraphs:
            texto_original = parrafo.text
            texto_nuevo = texto_original
            
            for patron, reemplazo in reemplazos:
                if patron in texto_nuevo:
                    texto_nuevo = texto_nuevo.replace(patron, reemplazo)
                    cambios_totales += 1
            
            if texto_nuevo != texto_original:
                parrafo.text = texto_nuevo
        
        # Procesar tablas
        for tabla in doc.tables:
            for fila in tabla.rows:
                for celda in fila.cells:
                    for parrafo in celda.paragraphs:
                        texto_original = parrafo.text
                        texto_nuevo = texto_original
                        
                        for patron, reemplazo in reemplazos:
                            if patron in texto_nuevo:
                                texto_nuevo = texto_nuevo.replace(patron, reemplazo)
                                cambios_totales += 1
                        
                        if texto_nuevo != texto_original:
                            parrafo.text = texto_nuevo
        
        # Guardar
        doc.save(ruta)
        print(f"✅ Modificado exitosamente - {cambios_totales} cambios realizados")
        return True
        
    except Exception as e:
        print(f"❌ ERROR: {e}")
        return False

# Procesar todas las plantillas
print("="*80)
print("  MODIFICACIÓN DE PLANTILLAS LEY KARIN")
print("="*80)

exitosos = 0
fallidos = 0

for config in plantillas:
    if modificar_plantilla(config):
        exitosos += 1
    else:
        fallidos += 1

print(f"\n{'='*80}")
print("  RESUMEN")
print(f"{'='*80}")
print(f"✅ Exitosos: {exitosos}")
print(f"❌ Fallidos: {fallidos}")
print(f"📊 Total: {len(plantillas)}")
print(f"{'='*80}")

input("\nPresiona ENTER para salir...")
