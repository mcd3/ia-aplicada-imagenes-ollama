# Parte 1: ordenar originales y generar versiones optimizadas en JPG y WebP

En muchos proyectos de digitalización, el problema no empieza cuando usamos inteligencia artificial. Empieza mucho antes: cuando tenemos una carpeta llena de imágenes originales, cada una con un tamaño, un formato y un uso posible diferente.

Las fotografías pueden venir de cámaras profesionales, drones, móviles, capturas 360, trabajos de campo, rutas, patrimonio, gastronomía, museos o contenidos preparados para redes sociales. Algunas llegan en JPG, otras en PNG, TIF, TIFF o BMP. Muchas son demasiado grandes para usarlas directamente en una web o para enviarlas a un modelo de visión.

Por eso este primer flujo prepara imágenes de forma masiva. La idea es sencilla: colocar todos los originales en una carpeta, ejecutar un script y obtener automáticamente una estructura ordenada con versiones optimizadas para web, redes sociales y análisis con IA.

## Qué problema resuelve

El objetivo es convertir una carpeta desordenada de originales en una estructura útil para producción real.

El sistema permite:

- reunir todos los originales en una sola carpeta, independientemente del formato;
- generar versiones en distintos tamaños;
- crear imágenes optimizadas en JPG para compatibilidad;
- crear imágenes en WebP para mejorar el rendimiento web;
- preparar una copia específica para que la IA pueda analizarla;
- guardar los originales en una carpeta separada;
- saber fácilmente qué fotos nuevas todavía no han sido procesadas.

Si después se añaden nuevas imágenes a la carpeta principal, esas fotos seguirán fuera de `original`, por lo que sabremos que todavía están pendientes de depurar y preparar.

## Requisito principal: ImageMagick

Para esta primera parte usamos ImageMagick, una herramienta para convertir, redimensionar y optimizar imágenes desde línea de comandos.

En Windows es importante que el comando `magick` quede disponible desde cualquier carpeta.

Comprobación:

```powershell
magick -version
```

## Carpetas que genera el script

```text
n
p
m
th
ig
original
ia
```

### `original`

Guarda una copia JPG del archivo original ya procesado. Al final, el archivo original se elimina de la carpeta principal para dejarla limpia y preparada para nuevas imágenes.

### `ia`

Contiene una versión específica para análisis con inteligencia artificial. No siempre interesa enviar a la IA una fotografía de máxima resolución.

### `n`

Versión grande para web, hasta 2500 px de ancho.

### `p`

Versión intermedia, hasta 1024 px de ancho.

### `m`

Versión media, hasta 760 px de ancho.

### `th`

Miniatura, hasta 320 px de ancho.

### `ig`

Versión vertical 1080 x 1350 px pensada para redes sociales.

## JPG y WebP

El script crea JPG para:

```text
n
p
m
th
ig
original
ia
```

Y WebP para:

```text
n
p
m
th
```

El JPG sigue siendo compatible y útil. WebP reduce peso y mejora el rendimiento en webs con muchas fotografías.

## Ejecución

Desde la carpeta donde están las fotos:

```powershell
cd D:/JABENITO/Fotos
& "D:/JABENITO/IA/scripts/procesamiento_masivo_fotos.ps1"
```

Si PowerShell bloquea la ejecución:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
```

## Resultado

```text
Fotos
|
|-- ia
|-- ig
|-- m
|-- n
|-- original
|-- p
|-- th
```

Ejemplo de salidas:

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

Esta primera fase deja el material preparado antes de usar IA: originales separados, versiones web generadas, WebP disponibles, miniaturas creadas, formato vertical para redes e imágenes ligeras para análisis.
