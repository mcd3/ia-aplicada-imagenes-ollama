# Cómo subir este proyecto a GitHub

## Opción A: subir desde GitHub Desktop

1. Crear un repositorio nuevo en GitHub.
2. Abrir GitHub Desktop.
3. File > Add local repository.
4. Seleccionar la carpeta `ia-aplicada-imagenes-ollama`.
5. Escribir un mensaje de commit, por ejemplo: `Primera versión del flujo de IA aplicada a imágenes`.
6. Pulsar **Commit to main**.
7. Pulsar **Publish repository**.

## Opción B: subir desde PowerShell

Desde la carpeta del proyecto:

```powershell
cd D:/JABENITO/IA/ia-aplicada-imagenes-ollama

git init
git add .
git commit -m "Primera versión del flujo de IA aplicada a imágenes"
git branch -M main
git remote add origin https://github.com/TU_USUARIO/ia-aplicada-imagenes-ollama.git
git push -u origin main
```

Cambia `TU_USUARIO` por tu usuario real de GitHub.

## Recomendación

Antes de subir, revisar que no haya imágenes reales, bases de datos, Excel generados ni carpetas de salida. `.gitignore` ya excluye las carpetas habituales de trabajo.
