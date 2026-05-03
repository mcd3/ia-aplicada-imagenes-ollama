# IA Aplicada: procesamiento masivo de imágenes con ImageMagick, Python y Ollama

Repositorio práctico para preparar imágenes de forma masiva y analizarlas con IA local.

El flujo está pensado para trabajos reales de web, redes sociales, publicaciones, turismo, patrimonio, museos, rutas, fotografía de naturaleza o archivo visual.

## Qué hace este proyecto

El sistema se divide en dos fases:

1. **Preparación masiva de imágenes** con PowerShell e ImageMagick.
   - Ordena originales.
   - Genera carpetas de salida.
   - Crea versiones JPG y WebP para web.
   - Crea una versión ligera para análisis con IA.
   - Prepara formatos para miniaturas y redes sociales.

2. **Análisis de imágenes con IA local** usando Python y Ollama.
   - Analiza cada imagen.
   - Obtiene descripción visual, elementos clave, categoría y tono.
   - Genera títulos, textos para Facebook, textos para Instagram y hashtags.
   - Guarda resultados en SQLite.
   - Exporta una hoja Excel para revisión editorial.

## Estructura del repositorio

```text
ia-aplicada-imagenes-ollama/
├── README.md
├── requirements.txt
├── estilo_jabenito.txt
├── scripts/
│   ├── procesamiento_masivo_fotos.ps1
│   ├── procesar_fotos_ollama.py
│   ├── procesar_fotos_ollama_v4_12_1_mover_analizadas.py
│   ├── ejecutar_v4_ideal.ps1
│   └── ejecutar_v4_la_ideal.txt
├── docs/
│   ├── parte_1_procesamiento_masivo_imagenes.md
│   ├── parte_2_analisis_imagenes_ollama.md
│   └── docx/
│       ├── IA_Aplicada_Parte_1_Procesamiento_Masivo_Imagenes.docx
│       └── IA_Aplicada_Parte_2_Analisis_Imagenes_Ollama.docx
└── examples/
    ├── input/
    └── output/
```

## Requisitos

- Windows 10 o superior.
- PowerShell.
- ImageMagick instalado y disponible como `magick`.
- Python instalado y disponible como `python` o `py`.
- Ollama instalado y funcionando en local.
- Modelos de Ollama descargados.

## Instalación rápida

### 1. Instalar ImageMagick

Descargar desde:

```text
https://imagemagick.org/download/
```

Durante la instalación, marcar la opción para añadir ImageMagick al PATH.

Comprobar:

```powershell
magick -version
```

### 2. Instalar Python

Descargar desde:

```text
https://www.python.org/downloads/windows/
```

Durante la instalación, marcar la opción **Add Python to PATH**.

Comprobar:

```powershell
python --version
python -m pip --version
```

### 3. Crear entorno virtual e instalar dependencias

```powershell
cd D:/JABENITO/IA
py -m venv .venv
./.venv/Scripts/Activate.ps1
pip install -r requirements.txt
```

Si PowerShell bloquea la activación:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
./.venv/Scripts/Activate.ps1
```

### 4. Instalar Ollama

En Windows:

```powershell
irm https://ollama.com/install.ps1 | iex
```

O descargar desde:

```text
https://ollama.com/download/windows
```

Comprobar:

```powershell
ollama --version
ollama list
```

### 5. Descargar modelos

Ejemplo:

```powershell
ollama pull gemma3:4b
ollama pull qwen2.5vl:7b
ollama pull qwen3:8b
ollama pull gemma4
```

El nombre exacto debe coincidir con los modelos disponibles en tu instalación de Ollama.

## Fase 1: preparar imágenes

Coloca las imágenes originales en una carpeta, por ejemplo:

```text
D:/JABENITO/Fotos
```

Ejecuta el script desde esa carpeta:

```powershell
cd D:/JABENITO/Fotos
& "D:/JABENITO/IA/scripts/procesamiento_masivo_fotos.ps1"
```

El script genera carpetas como:

```text
n/
p/
m/
th/
ig/
ia/
original/
```

Y salidas como:

```text
n/n_foto_001.jpg
n/n_foto_001.webp
p/p_foto_001.jpg
p/p_foto_001.webp
m/m_foto_001.jpg
m/m_foto_001.webp
th/th_foto_001.jpg
th/th_foto_001.webp
ig/ig_foto_001.jpg
ia/ia_foto_001.jpg
original/foto_001.jpg
```

## Fase 2: analizar imágenes con Ollama

Ejemplo de ejecución:

```powershell
cd D:/JABENITO/IA

python ./scripts/procesar_fotos_ollama_v4_12_1_mover_analizadas.py `
  --input "D:/JABENITO/Fotos" `
  --output-dir "D:/JABENITO/IA/salida" `
  --vision-model "gemma4" `
  --writer-model "qwen3:8b" `
  --batch-size 5 `
  --recursive `
  --folder-context `
  --style-file "D:/JABENITO/IA/estilo_jabenito.txt" `
  --move-processed `
  --processed-dir "D:/JABENITO/Fotos/analizadas" `
  --force
```

También se incluye una copia lista para ejecutar:

```powershell
./scripts/ejecutar_v4_ideal.ps1
```

El archivo `procesar_fotos_ollama.py` se mantiene como alias corto, pero el nombre original de trabajo es `procesar_fotos_ollama_v4_12_1_mover_analizadas.py`.

## Modelos probados

Se han probado varias combinaciones:

```text
v1 -> visión: gemma3:4b      | texto: qwen3:8b
v2 -> visión: qwen2.5vl:7b   | texto: qwen3:8b
v3 -> visión: qwen2.5vl:7b   | texto: qwen2.5vl:7b
v4 -> visión: gemma4         | texto: qwen3:8b
v5 -> visión: gemma4         | texto: gemma4
```

La mejor combinación práctica en estas pruebas ha sido:

```text
gemma4 para visión + qwen3:8b para escritura
```

El modelo de visión interpreta la imagen y el modelo escritor genera las publicaciones aplicando el archivo `estilo_jabenito.txt`.

## Salidas generadas

El script Python genera:

```text
publicaciones.db
publicaciones.xlsx
```

La base SQLite conserva el análisis completo. El Excel permite revisar, filtrar y seleccionar textos para publicar.

Columnas habituales:

```text
file_name
scene_type
summary
key_elements
mood
category
confidence
title
facebook_direct
facebook_emotional
instagram_direct
instagram_emotional
hashtags
recommended_variant
editorial_notes
status
error
processed_at
```

## Archivo de estilo

`estilo_jabenito.txt` define cómo debe escribir la IA:

- español de España;
- tono profesional, cercano y natural;
- sin frases vacías de marketing;
- sin exageraciones;
- sin inventar datos;
- textos útiles para Facebook e Instagram;
- hashtags pocos, concretos y relacionados con lo que se ve.

## Nota importante

Este repositorio no incluye imágenes reales. Las carpetas de trabajo y las salidas generadas están excluidas en `.gitignore` para evitar subir material pesado, privado o ya procesado.

## Licencia

Licencia pendiente de definir.
