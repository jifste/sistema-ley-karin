# Sistema Generador de Documentos Ley Karin

## 🎯 Sistema Completamente Nuevo - Simple y Funcional

Este es un sistema **ULTRA SIMPLE** que genera todos los documentos del procedimiento Ley Karin.

## 📋 Cómo Usar (3 Pasos)

### Paso 1: Llenar el Formulario

1. Abre el archivo **`formulario.html`** en tu navegador (doble clic)
2. Llena todos los campos con los datos del caso
3. Haz clic en **"Guardar Datos"**
4. Se descargará un archivo llamado `datos_caso.json`
5. **Guarda ese archivo en esta misma carpeta** (`ley_karin_final`)

### Paso 2: Generar los Documentos

1. Haz doble clic en **`GENERAR.bat`**
2. Espera a que termine (verás el progreso en la ventana)
3. Los documentos se generarán automáticamente

### Paso 3: Revisar los Resultados

1. Se abrirá automáticamente la carpeta con los documentos generados
2. Verás todos los documentos en formato Word (.docx)
3. También se generarán versiones en PDF

## 📁 Estructura del Proyecto

```
ley_karin_final/
├── formulario.html          ← Abre esto primero
├── GENERAR.bat              ← Ejecuta esto segundo
├── datos_caso.json          ← Se crea automáticamente
├── generar_documentos.py    ← Script (no tocar)
├── plantillas/              ← Tus 22 plantillas originales
│   ├── PRIMERA ETAPA/
│   └── SEGUNDA ETAPA/
└── Documentos_CASO_XXX/     ← Resultados (se crea automáticamente)
```

## ✅ Ventajas de Este Sistema

- ✅ **Sin servidor web** - No hay Flask, no hay problemas de encoding
- ✅ **Sin complicaciones** - Solo HTML + Python
- ✅ **Funciona offline** - No necesita internet
- ✅ **Simple de usar** - 3 pasos y listo

## ❓ Preguntas Frecuentes

**¿Dónde guardo el archivo JSON?**
En la misma carpeta donde está `GENERAR.bat`

**¿Puedo usar el formulario varias veces?**
Sí, cada vez que lo uses se descargará un nuevo `datos_caso.json`. Solo reemplaza el anterior.

**¿Dónde están los documentos generados?**
Se crea una carpeta nueva cada vez con el formato `Documentos_CASO_FECHA`

## 🔧 Solución de Problemas

**Si no se generan los documentos:**
1. Verifica que el archivo `datos_caso.json` esté en la carpeta
2. Verifica que la carpeta `plantillas` tenga los documentos Word
3. Revisa los mensajes de error en la ventana negra

**Si falta algún campo en los documentos:**
El sistema solo reemplaza los campos que reconoce. Si falta algo, avísame para agregar más patrones de reemplazo.
