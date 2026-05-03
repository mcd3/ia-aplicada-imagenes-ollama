# Parte 2: analizar imágenes con IA local y generar textos para redes

Una vez que tenemos las imágenes preparadas, empieza la segunda parte: analizar cada fotografía con inteligencia artificial y generar textos útiles para web, redes sociales y publicaciones.

La carpeta `ia` contiene imágenes optimizadas para que los modelos de visión trabajen de forma más ligera y estable. A partir de ahí usamos Python y Ollama para obtener información visual, palabras clave, títulos, textos para Facebook, textos para Instagram, hashtags y variantes editoriales.

La idea no es que la IA invente una historia a partir de una foto. La idea es que observe la imagen, describa lo que realmente se ve y genere textos publicables con un estilo controlado.

## Piezas del sistema

- Python: automatiza el proceso.
- Ollama: ejecuta modelos de IA en local.
- `estilo_jabenito.txt`: define el tono editorial.
- SQLite: guarda resultados estructurados.
- Excel: permite revisar y seleccionar textos.

## Instalación de Python

Descargar desde:

```text
https://www.python.org/downloads/windows/
```

Comprobar:

```powershell
python --version
python -m pip --version
```

## Entorno virtual

```powershell
cd D:/JABENITO/IA
py -m venv .venv
./.venv/Scripts/Activate.ps1
pip install -r requirements.txt
```

## Requisitos Python

```text
requests
pillow
openpyxl
```

Instalación:

```powershell
pip install requests pillow openpyxl
```

## Instalación de Ollama

En Windows:

```powershell
irm https://ollama.com/install.ps1 | iex
```

Comprobar:

```powershell
ollama --version
ollama list
```

## Descargar modelos

```powershell
ollama pull gemma3:4b
ollama pull qwen2.5vl:7b
ollama pull qwen3:8b
ollama pull gemma4
```

El nombre exacto del modelo debe coincidir con los modelos disponibles en la instalación de Ollama.

## Qué obtiene el análisis visual

El modelo de visión devuelve un JSON con campos como:

```text
scene_type
summary
key_elements
visible_text
mood
category
confidence
notes
```

Esto convierte una imagen en datos útiles: tipo de escena, resumen visual, elementos clave, categoría, tono y confianza.

## Qué genera el modelo escritor

A partir del análisis visual, el modelo escritor genera:

```text
title
facebook_direct
facebook_emotional
instagram_direct
instagram_emotional
hashtags
tone
recommended_variant
editorial_notes
```

Así obtenemos varias opciones para cada imagen: una versión directa, una versión más emocional, textos adaptados a Facebook e Instagram y hashtags concretos.

## Ejecución

```powershell
cd D:/JABENITO/IA

python ./scripts/procesar_fotos_ollama.py `
  --input "D:/JABENITO/Fotos/ia" `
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

## Salidas

```text
publicaciones.db
publicaciones.xlsx
```

La base SQLite conserva el análisis completo. El Excel permite revisar y usar los resultados.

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

## Combinaciones de modelos probadas

```text
v1 -> visión: gemma3:4b      | texto: qwen3:8b
v2 -> visión: qwen2.5vl:7b   | texto: qwen3:8b
v3 -> visión: qwen2.5vl:7b   | texto: qwen2.5vl:7b
v4 -> visión: gemma4         | texto: qwen3:8b
v5 -> visión: gemma4         | texto: gemma4
```

La mejor combinación práctica ha sido:

```text
gemma4 para visión + qwen3:8b para escritura
```

`gemma4` ha dado mejor resultado leyendo imágenes. `qwen3:8b` ha funcionado mejor como redactor: textos más controlados, directos y fáciles de usar.

## Por qué es útil

Este sistema permite transformar una carpeta de imágenes en una base de contenidos.

Sirve para:

- webs con galerías;
- publicaciones de redes sociales;
- fichas de patrimonio;
- imágenes de rutas;
- fotografía de naturaleza;
- gastronomía;
- turismo rural;
- museos y exposiciones;
- documentación de proyectos;
- organización interna de archivos visuales.

La IA no sustituye el criterio humano, pero hace una primera propuesta estructurada. Después se revisa, corrige y decide qué usar.

## Flujo completo

```text
1. Copiamos originales a una carpeta.
2. Ejecutamos el script de ImageMagick.
3. Se generan JPG y WebP para web.
4. Se crea una versión ligera para IA.
5. Ejecutamos el script de Python con Ollama.
6. La IA analiza cada imagen.
7. Se generan textos y hashtags.
8. Se exporta todo a Excel.
9. Revisamos y usamos los textos en web, redes o publicaciones.
```

Ese es el valor de la IA aplicada: no usarla como escaparate, sino como una herramienta concreta dentro de un flujo real de producción.
