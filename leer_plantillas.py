"""
Script para leer múltiples plantillas y analizar su contenido
"""
import sys
from docx import Document

sys.stdout.reconfigure(encoding='utf-8')

plantillas = [
    r"plantillas\SEGUNDA ETAPA\AMONESTACION\AMONESTACION.docx",
    r"plantillas\PRIMERA ETAPA\NOTI PR\Aviso de Inicio de Investigación PR.docx",
    r"plantillas\PRIMERA ETAPA\NOTI RRHH\Aviso de Inicio de Investigación RRHH.docx",
    r"plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIADO\COMUNICACIÓN INICIO DE INVESTIGACION PRESENCIAL.docx",
    r"plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIADO\COMUNICACIÓN INICIO DE INVESTIGACION TELEMATICA.docx",
    r"plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIANTE\NOTIFICACION INICIO MAS CITACION PRESENCIAL DENUNCIANTE.docx",
    r"plantillas\PRIMERA ETAPA\NOTIFICACION DENUNCIANTE\NOTIFICACION INICIO MAS CITACION TELEMATICA DENUNCIANTE.docx",
]

for plantilla in plantillas:
    print("=" * 80)
    print(f"PLANTILLA: {plantilla}")
    print("=" * 80)
    
    try:
        doc = Document(plantilla)
        
        # Leer primeros 10 párrafos
        for i, parrafo in enumerate(doc.paragraphs[:15], 1):
            if parrafo.text.strip():
                print(f"\nPárrafo {i}:")
                print(parrafo.text)
        
        # Leer tablas si existen
        if doc.tables:
            print(f"\n[TABLAS ENCONTRADAS: {len(doc.tables)}]")
            for i, tabla in enumerate(doc.tables[:2], 1):
                print(f"\nTabla {i}:")
                for fila in tabla.rows[:5]:
                    textos = [celda.text.strip() for celda in fila.cells if celda.text.strip()]
                    if textos:
                        print(" | ".join(textos))
        
    except Exception as e:
        print(f"ERROR: {e}")
    
    print("\n")
