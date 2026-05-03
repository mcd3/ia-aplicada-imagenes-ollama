cd D:\JABENITO\IA

python .\procesar_fotos_ollama_v4_12_1_mover_analizadas.py `
  --input "D:\JABENITO\Fotos" `
  --output-dir "D:\JABENITO\IA\salida" `
  --vision-model "gemma4" `
  --writer-model "qwen3:8b" `
  --batch-size 5 `
  --recursive `
  --folder-context `
  --style-file "D:\JABENITO\IA\estilo_jabenito.txt" `
  --move-processed `
  --processed-dir "D:\JABENITO\Fotos\analizadas" `
  --force