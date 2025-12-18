"""
Script para agregar nuevos campos al formulario HTML
"""
import sys

sys.stdout.reconfigure(encoding='utf-8')

# Leer el archivo
with open('formulario.html', 'r', encoding='utf-8') as f:
    content = f.read()

# Buscar la línea de Comuna Empresa y agregar los nuevos campos después
old_text = '<div class="form-group"><label>Comuna Empresa</label><input type="text" name="Comuna_Empresa"></div>'

new_text = '''<div class="form-group"><label>Comuna Empresa</label><input type="text" name="Comuna_Empresa"></div>
                    <div class="form-group"><label>Nombre Representante Legal</label><input type="text" name="Nombre_Representante"></div>
                    <div class="form-group"><label>RUT Representante Legal</label><input type="text" name="RUT_Representante"></div>
                    <div class="form-group"><label>Correo Electrónico Empresa</label><input type="email" name="Correo_Empresa"></div>'''

# Reemplazar
if old_text in content:
    content = content.replace(old_text, new_text)
    print("✅ Campos agregados al formulario")
else:
    print("❌ No se encontró el texto a reemplazar")
    print("Buscando variaciones...")
    # Intentar sin espacios extras
    import re
    # Normalizar espacios
    pattern = r'<div class="form-group"><label>Comuna Empresa</label><input type="text"\s+name="Comuna_Empresa"></div>'
    match = re.search(pattern, content)
    if match:
        print(f"Encontrado: {match.group()}")
        content = re.sub(pattern, new_text, content)
        print("✅ Campos agregados al formulario (con regex)")
    else:
        print("No se pudo encontrar el patrón")

# Guardar
with open('formulario.html', 'w', encoding='utf-8') as f:
    f.write(content)

print("\n✅ Formulario actualizado exitosamente")
