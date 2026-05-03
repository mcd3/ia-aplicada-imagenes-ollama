# Obtener el directorio actual
$dir = Get-Location

# Crear carpetas si no existen
$subcarpetas = @("n", "p", "m", "th", "ig", "original", "ia")
foreach ($carp in $subcarpetas) {
    $path = Join-Path $dir $carp
    if (-not (Test-Path $path)) {
        New-Item -ItemType Directory -Path $path | Out-Null
    }
}

# Buscar imágenes originales válidas del directorio actual
$originales = Get-ChildItem -Path $dir -File | Where-Object {
    $_.Extension -match '\.(jpe?g|png|bmp|tif|tiff)$'
}

foreach ($archivo in $originales) {
    $ruta = $archivo.FullName
    $base = [System.IO.Path]::GetFileNameWithoutExtension($archivo.Name)

    # Crear copia temporal con nombre seguro
    $ext = $archivo.Extension.ToLower()
    $rutaSegura = Join-Path $env:TEMP ("img_" + [guid]::NewGuid().ToString() + $ext)
    Copy-Item -LiteralPath $ruta -Destination $rutaSegura -Force

    # IMPORTANTE:
    # Forzar a ImageMagick a usar solo la primera página/capa del archivo
    $rutaMagick = "${rutaSegura}[0]"

    # Obtener dimensiones
    $dim = magick identify -format "%w %h" "$rutaMagick"
    $partes = $dim -split " "
    $ancho = [int]$partes[0]
    $alto  = [int]$partes[1]

    # Rutas JPG
    $nJpg   = Join-Path $dir "n\n_$base.jpg"
    $pJpg   = Join-Path $dir "p\p_$base.jpg"
    $mJpg   = Join-Path $dir "m\m_$base.jpg"
    $thJpg  = Join-Path $dir "th\th_$base.jpg"
    $igJpg  = Join-Path $dir "ig\ig_$base.jpg"
    $oriJpg = Join-Path $dir "original\$base.jpg"
    $iaJpg  = Join-Path $dir "ia\ia_$base.jpg"

    # Rutas WebP
    $nWebp  = Join-Path $dir "n\n_$base.webp"
    $pWebp  = Join-Path $dir "p\p_$base.webp"
    $mWebp  = Join-Path $dir "m\m_$base.webp"
    $thWebp = Join-Path $dir "th\th_$base.webp"

    # Temporales para Instagram
    $tmpBg = Join-Path $env:TEMP ("ig_bg_" + [guid]::NewGuid().ToString() + ".jpg")
    $tmpFg = Join-Path $env:TEMP ("ig_fg_" + [guid]::NewGuid().ToString() + ".png")

    # Crear JPG para web
    magick "$rutaMagick" -auto-orient -resize 2500x -quality 85 -strip "$nJpg"
    magick "$rutaMagick" -auto-orient -resize 1024x -quality 85 -strip "$pJpg"
    magick "$rutaMagick" -auto-orient -resize 760x  -quality 85 -strip "$mJpg"
    magick "$rutaMagick" -auto-orient -resize 320x  -quality 85 -strip "$thJpg"
    magick "$rutaMagick" -auto-orient -quality 90 -strip "$oriJpg"

    # Crear JPG específico para IA
    magick "$rutaMagick" -auto-orient -resize "2048x2048>" -quality 85 -strip "$iaJpg"

    # Crear versión Instagram según orientación
    if ($ancho -gt $alto) {
        # Horizontal: fondo desenfocado + imagen completa centrada
        magick "$rutaMagick" -auto-orient -resize "1080x1350^" -gravity center -extent 1080x1350 -blur 0x18 -strip "$tmpBg"
        magick "$rutaMagick" -auto-orient -resize "1080x1350" -background none -gravity center -extent 1080x1350 -strip "$tmpFg"
        magick "$tmpBg" "$tmpFg" -gravity center -compose over -composite -quality 90 -strip "$igJpg"
    }
    elseif ($alto -gt $ancho) {
        # Vertical: recorte centrado
        magick "$rutaMagick" -auto-orient -resize "1080x1350^" -gravity center -extent 1080x1350 -quality 90 -strip "$igJpg"
    }
    else {
        # Cuadrada: fondo desenfocado + imagen completa centrada
        magick "$rutaMagick" -auto-orient -resize "1080x1350^" -gravity center -extent 1080x1350 -blur 0x18 -strip "$tmpBg"
        magick "$rutaMagick" -auto-orient -resize "1080x1080" -background none -gravity center -extent 1080x1350 -strip "$tmpFg"
        magick "$tmpBg" "$tmpFg" -gravity center -compose over -composite -quality 90 -strip "$igJpg"
    }

    # Crear WebP de n_, p_, m_ y th_
    if (Test-Path $nJpg)  { magick "$nJpg"  -quality 80 -strip "$nWebp" }
    if (Test-Path $pJpg)  { magick "$pJpg"  -quality 80 -strip "$pWebp" }
    if (Test-Path $mJpg)  { magick "$mJpg"  -quality 80 -strip "$mWebp" }
    if (Test-Path $thJpg) { magick "$thJpg" -quality 80 -strip "$thWebp" }

    # Borrar temporales
    if (Test-Path "$tmpBg") { Remove-Item -LiteralPath "$tmpBg" -Force }
    if (Test-Path "$tmpFg") { Remove-Item -LiteralPath "$tmpFg" -Force }
    if (Test-Path "$rutaSegura") { Remove-Item -LiteralPath "$rutaSegura" -Force }

    # Borrar original del directorio actual
    Remove-Item -LiteralPath "$ruta" -Force
}

Write-Host "✅ Proceso completado: n_, p_, m_, th_, ig_, original e ia generados; WebP creado para n_, p_, m_ y th_; original borrado."