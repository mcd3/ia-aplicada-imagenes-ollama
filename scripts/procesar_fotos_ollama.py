
#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
Procesa fotos por lotes usando Ollama en local:
- Escanea una carpeta
- Extrae metadatos básicos y EXIF/GPS
- Analiza cada imagen con un modelo multimodal en Ollama
- Genera textos para Facebook e Instagram
- Guarda resultados en SQLite
- Exporta a XLSX

Dependencias:
    pip install requests pillow openpyxl

Ejemplo:
    python procesar_fotos_ollama.py ^
        --input "D:\\JABENITO\\Fotos" ^
        --output-dir "D:\\JABENITO\\IA\\salida" ^
        --vision-model "mistral-small3.1" ^
        --writer-model "mistral-small3.1" ^
        --batch-size 200
"""

from __future__ import annotations

import argparse
import base64
import datetime as dt
import hashlib
import json
import re
import os
import shutil
import sqlite3
import sys
import textwrap
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

try:
    import requests
except ImportError:
    print("Falta requests. Instala con: pip install requests", file=sys.stderr)
    raise

try:
    from PIL import ExifTags, Image
except ImportError:
    print("Falta Pillow. Instala con: pip install pillow", file=sys.stderr)
    raise

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font
except ImportError:
    print("Falta openpyxl. Instala con: pip install openpyxl", file=sys.stderr)
    raise


IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}

ANALYSIS_SCHEMA: Dict[str, Any] = {
    "type": "object",
    "properties": {
        "scene_type": {"type": "string"},
        "summary": {"type": "string"},
        "key_elements": {"type": "array", "items": {"type": "string"}},
        "visible_text": {"type": "string"},
        "mood": {"type": "string"},
        "category": {"type": "string"},
        "confidence": {"type": "integer"},
        "notes": {"type": "string"},
    },
    "required": [
        "scene_type",
        "summary",
        "key_elements",
        "visible_text",
        "mood",
        "category",
        "confidence",
        "notes",
    ],
}

POST_SCHEMA: Dict[str, Any] = {
    "type": "object",
    "properties": {
        "title": {"type": "string"},
        "facebook_direct": {"type": "string"},
        "facebook_emotional": {"type": "string"},
        "instagram_direct": {"type": "string"},
        "instagram_emotional": {"type": "string"},
        "hashtags": {"type": "array", "items": {"type": "string"}},
        "tone": {"type": "string"},
        "recommended_variant": {"type": "string"},
        "editorial_notes": {"type": "string"},
    },
    "required": [
        "title",
        "facebook_direct",
        "facebook_emotional",
        "instagram_direct",
        "instagram_emotional",
        "hashtags",
        "tone",
        "recommended_variant",
        "editorial_notes",
    ],
}

TEXT_SCHEMA: Dict[str, Any] = {
    "type": "object",
    "properties": {
        "text": {"type": "string"},
    },
    "required": ["text"],
}

HASHTAGS_SCHEMA: Dict[str, Any] = {
    "type": "object",
    "properties": {
        "hashtags": {"type": "array", "items": {"type": "string"}},
    },
    "required": ["hashtags"],
}

DEFAULT_BRAND_STYLE = """\
Escribe en español de España.
Tono: cercano, visual, profesional, humano y con mirada propia.
Evita exageraciones vacías y frases genéricas.
No inventes datos que no se vean o no estén en los metadatos.
Si no está claro, usa formulaciones prudentes.
Haz textos útiles para Facebook e Instagram.
No uses emojis salvo que luego yo quiera añadirlos manualmente.
Los hashtags deben ser razonables y no abusivos.
"""


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Procesa fotos con Ollama y guarda resultados en SQLite/XLSX."
    )
    parser.add_argument("--input", required=True, help="Carpeta raíz con imágenes.")
    parser.add_argument(
        "--output-dir",
        required=True,
        help="Carpeta de salida para DB/XLSX/logs.",
    )
    parser.add_argument(
        "--vision-model",
        default="mistral-small3.1",
        help="Modelo multimodal de Ollama para analizar imágenes.",
    )
    parser.add_argument(
        "--writer-model",
        default="",
        help="Modelo para redactar textos. Si se deja vacío, usa el mismo que vision-model.",
    )
    parser.add_argument(
        "--ollama-url",
        default="http://localhost:11434/api/generate",
        help="URL del endpoint generate de Ollama.",
    )
    parser.add_argument(
        "--batch-size",
        type=int,
        default=200,
        help="Número de fotos por lote interno. La ejecución sigue hasta terminar todas las pendientes.",
    )
    parser.add_argument(
        "--recursive",
        action="store_true",
        help="Busca imágenes recursivamente.",
    )
    parser.add_argument(
        "--xlsx-name",
        default="publicaciones.xlsx",
        help="Nombre del fichero XLSX de salida.",
    )
    parser.add_argument(
        "--db-name",
        default="publicaciones.db",
        help="Nombre del fichero SQLite de salida.",
    )
    parser.add_argument(
        "--style-file",
        default="",
        help="Ruta a un TXT con estilo editorial. Si no se indica, usa el estilo por defecto.",
    )
    parser.add_argument(
        "--folder-context",
        action="store_true",
        help="Añade el nombre de la carpeta como pista para clasificar/redactar.",
    )
    parser.add_argument(
        "--keep-alive",
        default="30m",
        help="Tiempo para mantener el modelo cargado en memoria.",
    )
    parser.add_argument(
        "--temperature",
        type=float,
        default=0.0,
        help="Temperatura para las llamadas al modelo.",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Reprocesa aunque el archivo ya exista en la base de datos.",
    )
    parser.add_argument(
        "--move-processed",
        action="store_true",
        help="Mueve las imágenes procesadas correctamente a una carpeta de analizadas.",
    )
    parser.add_argument(
        "--processed-dir",
        default="",
        help="Carpeta destino para mover imágenes procesadas. Si se deja vacío y se usa --move-processed, se creará una carpeta 'analizadas' dentro de output-dir.",
    )
    return parser.parse_args()


def ensure_dirs(output_dir: Path) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)


def load_style(style_file: str) -> str:
    if not style_file:
        return DEFAULT_BRAND_STYLE
    path = Path(style_file)
    if not path.is_file():
        raise FileNotFoundError(f"No existe el fichero de estilo: {style_file}")
    return path.read_text(encoding="utf-8")


def init_db(db_path: Path) -> sqlite3.Connection:
    conn = sqlite3.connect(str(db_path))
    conn.row_factory = sqlite3.Row
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS photos (
            path TEXT PRIMARY KEY,
            file_name TEXT,
            folder_name TEXT,
            size_bytes INTEGER,
            mtime REAL,
            sha1 TEXT,
            date_exif TEXT,
            gps_lat REAL,
            gps_lon REAL,
            analysis_json TEXT,
            post_json TEXT,
            scene_type TEXT,
            summary TEXT,
            key_elements TEXT,
            visible_text TEXT,
            mood TEXT,
            category TEXT,
            confidence INTEGER,
            notes TEXT,
            title TEXT,
            facebook_caption TEXT,
            instagram_caption TEXT,
            facebook_direct TEXT,
            facebook_emotional TEXT,
            instagram_direct TEXT,
            instagram_emotional TEXT,
            hashtags TEXT,
            tone TEXT,
            recommended_variant TEXT,
            editorial_notes TEXT,
            status TEXT,
            error TEXT,
            processed_at TEXT
        )
        """
    )
    conn.commit()

    existing_columns = {
        row["name"] for row in conn.execute("PRAGMA table_info(photos)").fetchall()
    }
    extra_columns = {
        "facebook_direct": "TEXT",
        "facebook_emotional": "TEXT",
        "instagram_direct": "TEXT",
        "instagram_emotional": "TEXT",
        "recommended_variant": "TEXT",
        "editorial_notes": "TEXT",
    }
    for col, col_type in extra_columns.items():
        if col not in existing_columns:
            conn.execute(f"ALTER TABLE photos ADD COLUMN {col} {col_type}")
    conn.commit()
    return conn


def list_images(root: Path, recursive: bool) -> List[Path]:
    pattern = "**/*" if recursive else "*"
    files = []
    for path in root.glob(pattern):
        if path.is_file() and path.suffix.lower() in IMAGE_EXTENSIONS:
            files.append(path)
    files.sort()
    return files


def get_file_signature(path: Path) -> Tuple[int, float]:
    stat = path.stat()
    return stat.st_size, stat.st_mtime


def should_process(conn: sqlite3.Connection, path: Path, force: bool = False) -> bool:
    if force:
        return True
    size_bytes, mtime = get_file_signature(path)
    row = conn.execute(
        "SELECT size_bytes, mtime, status FROM photos WHERE path = ?",
        (str(path),),
    ).fetchone()
    if row is None:
        return True
    if row["status"] != "done":
        return True
    if row["size_bytes"] != size_bytes:
        return True
    if abs(float(row["mtime"]) - float(mtime)) > 0.0001:
        return True
    return False


def sha1_file(path: Path, chunk_size: int = 1024 * 1024) -> str:
    h = hashlib.sha1()
    with path.open("rb") as f:
        while True:
            chunk = f.read(chunk_size)
            if not chunk:
                break
            h.update(chunk)
    return h.hexdigest()


def _ratio_to_float(value: Any) -> float:
    if isinstance(value, (int, float)):
        return float(value)
    if hasattr(value, "numerator") and hasattr(value, "denominator"):
        if value.denominator == 0:
            return 0.0
        return float(value.numerator) / float(value.denominator)
    if isinstance(value, tuple) and len(value) == 2 and value[1] != 0:
        return float(value[0]) / float(value[1])
    return float(value)


def _gps_to_decimal(coords: Any, ref: str) -> Optional[float]:
    try:
        degrees = _ratio_to_float(coords[0])
        minutes = _ratio_to_float(coords[1])
        seconds = _ratio_to_float(coords[2])
        value = degrees + (minutes / 60.0) + (seconds / 3600.0)
        if ref in ("S", "W"):
            value = -value
        return round(value, 8)
    except Exception:
        return None


def extract_image_metadata(path: Path) -> Dict[str, Any]:
    result: Dict[str, Any] = {
        "date_exif": "",
        "gps_lat": None,
        "gps_lon": None,
        "width": None,
        "height": None,
    }

    try:
        with Image.open(path) as img:
            result["width"], result["height"] = img.size
            exif = img.getexif()
            if not exif:
                return result

            tag_map = {}
            for key, value in exif.items():
                tag_name = ExifTags.TAGS.get(key, key)
                tag_map[tag_name] = value

            if "DateTimeOriginal" in tag_map:
                result["date_exif"] = str(tag_map["DateTimeOriginal"])
            elif "DateTime" in tag_map:
                result["date_exif"] = str(tag_map["DateTime"])

            gps_info = tag_map.get("GPSInfo")
            if gps_info:
                gps_parsed = {
                    ExifTags.GPSTAGS.get(k, k): v for k, v in gps_info.items()
                }
                lat = gps_parsed.get("GPSLatitude")
                lat_ref = gps_parsed.get("GPSLatitudeRef")
                lon = gps_parsed.get("GPSLongitude")
                lon_ref = gps_parsed.get("GPSLongitudeRef")

                if lat and lat_ref:
                    result["gps_lat"] = _gps_to_decimal(lat, lat_ref)
                if lon and lon_ref:
                    result["gps_lon"] = _gps_to_decimal(lon, lon_ref)
    except Exception:
        pass

    return result


def image_to_base64(path: Path) -> str:
    return base64.b64encode(path.read_bytes()).decode("utf-8")


def extract_json_text(text: str) -> Dict[str, Any]:
    text = (text or "").strip()
    if not text:
        raise ValueError("Respuesta vacía del modelo.")

    try:
        return json.loads(text)
    except json.JSONDecodeError:
        start = text.find("{")
        end = text.rfind("}")
        if start >= 0 and end > start:
            return json.loads(text[start : end + 1])
        raise


def ollama_generate(
    ollama_url: str,
    model: str,
    prompt: str,
    schema: Dict[str, Any],
    images_b64: Optional[List[str]] = None,
    keep_alive: str = "30m",
    temperature: float = 0.2,
) -> Dict[str, Any]:
    payload: Dict[str, Any] = {
        "model": model,
        "prompt": prompt,
        "format": schema,
        "stream": False,
        "keep_alive": keep_alive,
        "options": {
            "temperature": temperature,
        },
    }
    if images_b64:
        payload["images"] = images_b64

    response = requests.post(ollama_url, json=payload, timeout=600)
    response.raise_for_status()
    data = response.json()

    raw_text = data.get("response", "")
    return extract_json_text(raw_text)




def _normalize_basic(value: Any) -> str:
    value = clean_text(value).strip().lower()
    value = value.replace("_", " ").replace("-", " ")
    value = " ".join(value.split())
    return value


def normalize_scene_type(value: Any) -> str:
    v = _normalize_basic(value)
    mapping = {
        "food": "comida",
        "dish": "comida",
        "plate": "comida",
        "abstract": "abstracto",
        "exterior": "exterior",
        "outdoor": "exterior",
        "nature": "naturaleza",
        "close up": "primer plano",
        "closeup": "primer plano",
        "macro": "primer plano",
        "darkness": "oscuridad",
        "landscape": "paisaje",
        "portrait": "retrato",
        "architecture": "arquitectura",
    }
    return mapping.get(v, v)


def normalize_mood(value: Any) -> str:
    v = _normalize_basic(value)
    mapping = {
        "neutral": "neutro",
        "neutro": "neutro",
        "calm": "sereno",
        "calma": "sereno",
        "serene": "sereno",
        "sereno": "sereno",
        "dark": "oscuro",
        "oscuro": "oscuro",
        "dramatic": "dramático",
        "drama": "dramático",
        "joyful": "alegre",
        "happy": "alegre",
        "alegre": "alegre",
    }
    return mapping.get(v, v)


def normalize_category(value: Any) -> str:
    v = _normalize_basic(value)
    mapping = {
        "food": "gastronomía",
        "dish": "gastronomía",
        "comida": "gastronomía",
        "gastronomia": "gastronomía",
        "gastronomía": "gastronomía",
        "abstract": "abstracto",
        "abstracto": "abstracto",
        "nature": "naturaleza",
        "naturaleza": "naturaleza",
        "flora": "naturaleza",
        "landscape": "paisaje",
        "paisaje": "paisaje",
        "portrait": "retrato",
        "retrato": "retrato",
        "architecture": "arquitectura",
        "arquitectura": "arquitectura",
        "people": "personas",
        "persona": "personas",
        "personas": "personas",
    }
    return mapping.get(v, v)


def normalize_analysis_fields(analysis: Dict[str, Any]) -> Dict[str, Any]:
    fixed = dict(analysis)
    fixed["scene_type"] = normalize_scene_type(fixed.get("scene_type", ""))
    fixed["mood"] = normalize_mood(fixed.get("mood", ""))
    fixed["category"] = normalize_category(fixed.get("category", ""))
    return fixed

def build_analysis_prompt(
    image_path: Path,
    metadata: Dict[str, Any],
    folder_context: bool,
) -> str:
    context_parts = [
        f"Archivo: {image_path.name}",
    ]
    if folder_context:
        context_parts.append(f"Carpeta: {image_path.parent.name}")
    hints = extract_filename_hints(image_path)
    if hints:
        context_parts.append(f"Pistas del nombre de archivo: {', '.join(hints)}")
    if metadata.get("date_exif"):
        context_parts.append(f"Fecha EXIF: {metadata['date_exif']}")
    if metadata.get("gps_lat") is not None and metadata.get("gps_lon") is not None:
        context_parts.append(
            f"GPS: {metadata['gps_lat']}, {metadata['gps_lon']}"
        )

    context = "\n".join(context_parts)

    return textwrap.dedent(
        f"""
        Analiza la imagen con precisión y sin inventar.
        Devuelve SOLO un JSON válido con el schema indicado.

        Reglas:
        - No inventes ubicaciones, marcas, eventos, estaciones, recetas, tradiciones o especies.
        - No uses asociaciones comunes para completar lo que falta.
        - Usa el nombre del archivo solo como pista secundaria, nunca como prueba suficiente.
        - Si no hay texto legible, pon una cadena vacía en visible_text.
        - confidence es un entero de 0 a 100.
        - summary debe ser una descripción visual breve y útil.
        - key_elements debe listar los elementos principales visibles.
        - category debe ser una categoría útil para una futura publicación.
        - Si algo no está claro, descríbelo de forma neutra.

        Contexto:
        {context}
        """
    ).strip()


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()




def extract_filename_hints(image_path: Path) -> List[str]:
    stem = image_path.stem
    raw_parts = re.split(r"[_\-\s]+", stem)
    hints: List[str] = []
    seen = set()
    ignored = {
        "jpg", "jpeg", "png", "tif", "tiff", "img", "dsc", "foto",
        "jabenito", "destino", "gredos", "copy", "edited", "edit", "final",
        "o", "p"
    }
    for part in raw_parts:
        token = re.sub(r"[^A-Za-zÁÉÍÓÚÜÑáéíóúüñ0-9]", "", part).strip()
        if not token:
            continue
        lowered = token.lower()
        if lowered in ignored:
            continue
        if lowered.isdigit():
            continue
        if len(lowered) <= 2:
            continue
        if lowered in seen:
            continue
        seen.add(lowered)
        hints.append(token)
    return hints[:8]

def normalize_hashtags(values: Any) -> List[str]:
    if not isinstance(values, list):
        return []
    output: List[str] = []
    seen = set()
    for item in values:
        tag = str(item).strip().lstrip("#").replace(" ", "")
        if not tag:
            continue
        normalized = f"#{tag}"
        lowered = normalized.lower()
        if lowered in seen:
            continue
        seen.add(lowered)
        output.append(normalized)
    return output

def has_truncation_markers(text_value: str) -> bool:
    value = clean_text(text_value)
    return "..." in value or "…" in value


def build_fallback_text(
    analysis: Dict[str, Any],
    piece_name: str,
) -> str:
    summary = clean_text(analysis.get("summary", ""))
    category = clean_text(analysis.get("category", ""))
    if not summary:
        summary = "Imagen analizada de forma visual y descriptiva."
    if piece_name == "un título corto":
        if category:
            return category.capitalize()
        return "Publicación visual"
    if "Instagram" in piece_name:
        return summary
    return summary


def repair_text_piece(
    ollama_url: str,
    model: str,
    base_context: str,
    original_text: str,
    piece_name: str,
    keep_alive: str,
) -> str:
    prompt = f"""
        {base_context}

        Tarea:
        Reescribe este {piece_name} para que quede completo, natural y publicable.

        Texto a corregir:
        {original_text}

        Reglas:
        - No uses puntos suspensivos ni recortes.
        - No dejes palabras cortadas.
        - No inventes datos nuevos.
        - Mantén un tono claro y natural.

        Devuelve solo JSON válido con esta forma:
        {{
          "text": "Texto completo y publicable"
        }}
    """.strip()

    result = ollama_generate(
        ollama_url=ollama_url,
        model=model,
        prompt=prompt,
        schema=TEXT_SCHEMA,
        images_b64=None,
        keep_alive=keep_alive,
        temperature=0.0,
    )
    return clean_text(result.get("text", ""))



def build_generation_context(
    style_text: str,
    analysis: Dict[str, Any],
    image_path: Path,
    folder_context: bool,
) -> str:
    parent_name = image_path.parent.name if folder_context else ""
    file_hints = extract_filename_hints(image_path)
    hints_text = ", ".join(file_hints) if file_hints else ""
    return f"""
        Eres un redactor editorial para publicaciones de Facebook e Instagram en español de España.

        Estilo deseado:
        {style_text}

        Contexto de archivo:
        - file_name: {image_path.name}
        - parent_folder: {parent_name}
        - file_name_hints: {hints_text}

        Información de la imagen:
        {json.dumps(analysis, ensure_ascii=False, indent=2)}

        Reglas generales:
        - No inventes datos.
        - Puedes aprovechar términos del nombre del archivo solo si encajan con lo visible o con el análisis.
        - Si el nombre del archivo sugiere algo no confirmado visualmente, no lo afirmes como hecho.
        - No uses puntos suspensivos, abreviaciones con "..." ni frases recortadas.
        - No uses tópicos vacíos.
        - Si algo no está claro, sé prudente y visual.
        - No cites lugares, fechas, recetas, tradiciones o marcas salvo base clara.
        - El texto debe quedar completo y publicable.
    """.strip()


def generate_text_piece(
    ollama_url: str,
    model: str,
    analysis: Dict[str, Any],
    base_context: str,
    piece_name: str,
    piece_rules: str,
    keep_alive: str,
    temperature: float,
    retries: int = 2,
) -> str:
    prompt = f"""
        {base_context}

        Tarea:
        Genera únicamente {piece_name}.

        Reglas específicas:
        {piece_rules}

        Devuelve solo JSON válido con esta forma:
        {{
          "text": "Texto completo y publicable"
        }}
    """.strip()

    last_text = ""
    for attempt in range(retries):
        retry_suffix = ""
        if attempt > 0:
            retry_suffix = "\n\nIMPORTANTE: reescribe el texto completo, sin puntos suspensivos, sin cortes y sin frases incompletas."
        result = ollama_generate(
            ollama_url=ollama_url,
            model=model,
            prompt=prompt + retry_suffix,
            schema=TEXT_SCHEMA,
            images_b64=None,
            keep_alive=keep_alive,
            temperature=temperature,
        )
        value = clean_text(result.get("text", ""))
        last_text = value
        if value and not has_truncation_markers(value):
            return value

    repaired = repair_text_piece(
        ollama_url=ollama_url,
        model=model,
        base_context=base_context,
        original_text=last_text,
        piece_name=piece_name,
        keep_alive=keep_alive,
    )
    if repaired and not has_truncation_markers(repaired):
        return repaired

    return build_fallback_text(
        analysis=analysis,
        piece_name=piece_name,
    )


def generate_hashtags_piece(
    ollama_url: str,
    model: str,
    base_context: str,
    keep_alive: str,
    temperature: float,
    retries: int = 2,
) -> List[str]:
    prompt = f"""
        {base_context}

        Tarea:
        Genera únicamente hashtags para la publicación.

        Reglas específicas:
        - Devuelve entre 3 y 6 hashtags.
        - Deben ser concretos.
        - Deben relacionarse con lo que se ve o con el contexto explícito.
        - No repitas hashtags.
        - No uses hashtags genéricos vacíos.

        Devuelve solo JSON válido con esta forma:
        {{
          "hashtags": ["flores", "detalle", "naturaleza"]
        }}
    """.strip()

    last_tags: List[str] = []
    for _ in range(retries):
        result = ollama_generate(
            ollama_url=ollama_url,
            model=model,
            prompt=prompt,
            schema=HASHTAGS_SCHEMA,
            images_b64=None,
            keep_alive=keep_alive,
            temperature=temperature,
        )
        tags = normalize_hashtags(result.get("hashtags", []))
        last_tags = tags
        if 3 <= len(tags) <= 6:
            return tags
    return last_tags


def split_sentences(text: str) -> List[str]:
    text = clean_text(text)
    if not text:
        return []
    parts = re.split(r"(?<=[\.!?])\s+", text)
    return [p.strip() for p in parts if p.strip()]


def shorten_text(text: str, max_sentences: int = 2, max_chars: int = 180) -> str:
    text = clean_text(text)
    if not text:
        return ""

    sentences = split_sentences(text)
    if not sentences:
        sentences = [text]

    best = ""
    for i in range(1, min(len(sentences), max_sentences) + 1):
        candidate = " ".join(sentences[:i]).strip()
        if len(candidate) <= max_chars:
            best = candidate
        else:
            break

    if best:
        return best

    candidate = sentences[0].strip()
    if len(candidate) <= max_chars:
        return candidate

    cut = candidate[:max_chars].rstrip(" ,;:-")
    for separator in [",", ";", ":"]:
        pos = cut.rfind(separator)
        if pos > max_chars * 0.55:
            cut = cut[:pos]
            break

    last_space = cut.rfind(" ")
    if last_space > max_chars * 0.6:
        cut = cut[:last_space]

    trailing_bad_words = {
        "de", "del", "la", "las", "el", "los", "y", "o", "en", "con",
        "para", "por", "que", "una", "un"
    }
    words = cut.strip(" ,;:-.").split()
    while words and words[-1].lower() in trailing_bad_words:
        words.pop()

    cleaned = " ".join(words).strip(" ,;:-.")
    if not cleaned:
        cleaned = candidate[:max_chars].strip(" ,;:-.")
    return cleaned + "."


def optimize_instagram_text(instagram_text: str, facebook_text: str, emotional: bool = False) -> str:
    ig = clean_text(instagram_text)
    fb = clean_text(facebook_text)
    if not ig:
        return shorten_text(fb, max_sentences=1 if not emotional else 2, max_chars=140 if not emotional else 170)

    too_similar = ig == fb or (fb and len(ig) >= int(len(fb) * 0.9))
    if too_similar:
        return shorten_text(
            ig,
            max_sentences=1 if not emotional else 2,
            max_chars=140 if not emotional else 170,
        )

    return shorten_text(
        ig,
        max_sentences=1 if not emotional else 2,
        max_chars=140 if not emotional else 170,
    )


def choose_recommended_variant(
    analysis: Dict[str, Any],
    facebook_direct: str,
    facebook_emotional: str,
) -> str:
    if "..." in facebook_emotional or "…" in facebook_emotional:
        return "directo"
    if not facebook_emotional.strip():
        return "directo"

    category = clean_text(analysis.get("category", "")).lower()
    scene_type = clean_text(analysis.get("scene_type", "")).lower()
    mood = clean_text(analysis.get("mood", "")).lower()
    confidence = int(analysis.get("confidence", 0) or 0)

    if category in {"naturaleza", "abstracto", "paisaje"}:
        return "emocional"

    if category in {"gastronomía", "arquitectura"} and confidence >= 90:
        return "directo"

    if mood in {"sereno", "alegre", "dramático"} and scene_type in {"primer plano", "paisaje", "abstracto"}:
        return "emocional"

    return "directo"


def build_editorial_notes(analysis: Dict[str, Any], recommended_variant: str) -> str:
    category = clean_text(analysis.get("category", ""))
    confidence = analysis.get("confidence", 0)
    note = f"Enfoque {recommended_variant}"
    if category:
        note += f"; categoría: {category}"
    if confidence:
        note += f"; confianza visual: {confidence}"
    return note


def generate_post_texts(
    ollama_url: str,
    model: str,
    analysis: Dict[str, Any],
    image_path: Path,
    style_text: str,
    folder_context: bool,
    keep_alive: str,
    temperature: float,
) -> Dict[str, Any]:
    base_context = build_generation_context(
        style_text=style_text,
        analysis=analysis,
        image_path=image_path,
        folder_context=folder_context,
    )

    title = generate_text_piece(
        ollama_url=ollama_url,
        model=model,
        analysis=analysis,
        base_context=base_context,
        piece_name="un título corto",
        piece_rules="""
        - Entre 3 y 8 palabras.
        - Claro, útil y natural.
        - Sin punto final.
        """,
        keep_alive=keep_alive,
        temperature=temperature,
    )

    facebook_direct = generate_text_piece(
        ollama_url=ollama_url,
        model=model,
        analysis=analysis,
        base_context=base_context,
        piece_name="el texto directo para Facebook",
        piece_rules="""
        - Entre 2 y 4 frases.
        - Claro, sobrio y publicable.
        - Cero relleno literario.
        - Debe sonar natural y completo.
        """,
        keep_alive=keep_alive,
        temperature=temperature,
    )

    facebook_emotional = generate_text_piece(
        ollama_url=ollama_url,
        model=model,
        analysis=analysis,
        base_context=base_context,
        piece_name="el texto emocional para Facebook",
        piece_rules="""
        - Entre 2 y 4 frases.
        - Más humano y evocador, pero sin exagerar.
        - Sin tópicos ni frases vacías.
        - Debe sonar natural y completo.
        """,
        keep_alive=keep_alive,
        temperature=temperature,
    )

    instagram_direct = generate_text_piece(
        ollama_url=ollama_url,
        model=model,
        analysis=analysis,
        base_context=base_context,
        piece_name="el texto directo para Instagram",
        piece_rules="""
        - Entre 1 y 3 frases.
        - Breve, natural y visual.
        - Directo y publicable.
        """,
        keep_alive=keep_alive,
        temperature=temperature,
    )

    instagram_emotional = generate_text_piece(
        ollama_url=ollama_url,
        model=model,
        analysis=analysis,
        base_context=base_context,
        piece_name="el texto emocional para Instagram",
        piece_rules="""
        - Entre 1 y 3 frases.
        - Cercano, visual y humano.
        - Sin frases grandilocuentes.
        - Debe sonar natural y completo.
        """,
        keep_alive=keep_alive,
        temperature=temperature,
    )

    instagram_direct = optimize_instagram_text(
        instagram_text=instagram_direct,
        facebook_text=facebook_direct,
        emotional=False,
    )
    instagram_emotional = optimize_instagram_text(
        instagram_text=instagram_emotional,
        facebook_text=facebook_emotional,
        emotional=True,
    )

    hashtags = generate_hashtags_piece(
        ollama_url=ollama_url,
        model=model,
        base_context=base_context,
        keep_alive=keep_alive,
        temperature=temperature,
    )

    recommended_variant = choose_recommended_variant(
        analysis=analysis,
        facebook_direct=facebook_direct,
        facebook_emotional=facebook_emotional,
    )
    editorial_notes = build_editorial_notes(
        analysis=analysis,
        recommended_variant=recommended_variant,
    )

    return {
        "title": title,
        "facebook_direct": facebook_direct,
        "facebook_emotional": facebook_emotional,
        "instagram_direct": instagram_direct,
        "instagram_emotional": instagram_emotional,
        "hashtags": hashtags,
        "tone": recommended_variant,
        "recommended_variant": recommended_variant,
        "editorial_notes": editorial_notes,
    }


def save_result(
    conn: sqlite3.Connection,
    image_path: Path,
    analysis: Dict[str, Any],
    post: Dict[str, Any],
    error: str = "",
) -> None:
    size_bytes, mtime = get_file_signature(image_path)
    sha1 = sha1_file(image_path)
    metadata = extract_image_metadata(image_path)

    conn.execute(
        """
        INSERT INTO photos (
            path, file_name, folder_name, size_bytes, mtime, sha1,
            date_exif, gps_lat, gps_lon,
            analysis_json, post_json,
            scene_type, summary, key_elements, visible_text, mood, category,
            confidence, notes,
            title, facebook_caption, instagram_caption,
            facebook_direct, facebook_emotional, instagram_direct, instagram_emotional,
            hashtags, tone, recommended_variant, editorial_notes,
            status, error, processed_at
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(path) DO UPDATE SET
            file_name=excluded.file_name,
            folder_name=excluded.folder_name,
            size_bytes=excluded.size_bytes,
            mtime=excluded.mtime,
            sha1=excluded.sha1,
            date_exif=excluded.date_exif,
            gps_lat=excluded.gps_lat,
            gps_lon=excluded.gps_lon,
            analysis_json=excluded.analysis_json,
            post_json=excluded.post_json,
            scene_type=excluded.scene_type,
            summary=excluded.summary,
            key_elements=excluded.key_elements,
            visible_text=excluded.visible_text,
            mood=excluded.mood,
            category=excluded.category,
            confidence=excluded.confidence,
            notes=excluded.notes,
            title=excluded.title,
            facebook_caption=excluded.facebook_caption,
            instagram_caption=excluded.instagram_caption,
            facebook_direct=excluded.facebook_direct,
            facebook_emotional=excluded.facebook_emotional,
            instagram_direct=excluded.instagram_direct,
            instagram_emotional=excluded.instagram_emotional,
            hashtags=excluded.hashtags,
            tone=excluded.tone,
            recommended_variant=excluded.recommended_variant,
            editorial_notes=excluded.editorial_notes,
            status=excluded.status,
            error=excluded.error,
            processed_at=excluded.processed_at
        """,
        (
            str(image_path),
            image_path.name,
            image_path.parent.name,
            size_bytes,
            mtime,
            sha1,
            metadata.get("date_exif", ""),
            metadata.get("gps_lat"),
            metadata.get("gps_lon"),
            json.dumps(analysis, ensure_ascii=False),
            json.dumps(post, ensure_ascii=False),
            analysis.get("scene_type", ""),
            analysis.get("summary", ""),
            json.dumps(analysis.get("key_elements", []), ensure_ascii=False),
            analysis.get("visible_text", ""),
            analysis.get("mood", ""),
            analysis.get("category", ""),
            analysis.get("confidence", 0),
            analysis.get("notes", ""),
            post.get("title", ""),
            post.get("facebook_direct", ""),
            post.get("instagram_direct", ""),
            post.get("facebook_direct", ""),
            post.get("facebook_emotional", ""),
            post.get("instagram_direct", ""),
            post.get("instagram_emotional", ""),
            ", ".join(post.get("hashtags", [])),
            post.get("tone", ""),
            post.get("recommended_variant", ""),
            post.get("editorial_notes", ""),
            "done" if not error else "error",
            error,
            dt.datetime.now().isoformat(timespec="seconds"),
        ),
    )
    conn.commit()


def save_error(conn: sqlite3.Connection, image_path: Path, error: str) -> None:
    size_bytes, mtime = get_file_signature(image_path)
    metadata = extract_image_metadata(image_path)

    conn.execute(
        """
        INSERT INTO photos (
            path, file_name, folder_name, size_bytes, mtime, sha1,
            date_exif, gps_lat, gps_lon,
            analysis_json, post_json,
            scene_type, summary, key_elements, visible_text, mood, category,
            confidence, notes,
            title, facebook_caption, instagram_caption,
            facebook_direct, facebook_emotional, instagram_direct, instagram_emotional,
            hashtags, tone, recommended_variant, editorial_notes,
            status, error, processed_at
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, '', '', '', '', '', '', '', '', 0, '', '', '', '', '', '', '', '', '', '', '', '', 'error', ?, ?)
        ON CONFLICT(path) DO UPDATE SET
            file_name=excluded.file_name,
            folder_name=excluded.folder_name,
            size_bytes=excluded.size_bytes,
            mtime=excluded.mtime,
            date_exif=excluded.date_exif,
            gps_lat=excluded.gps_lat,
            gps_lon=excluded.gps_lon,
            status='error',
            error=excluded.error,
            processed_at=excluded.processed_at
        """,
        (
            str(image_path),
            image_path.name,
            image_path.parent.name,
            size_bytes,
            mtime,
            "",
            metadata.get("date_exif", ""),
            metadata.get("gps_lat"),
            metadata.get("gps_lon"),
            error[:4000],
            dt.datetime.now().isoformat(timespec="seconds"),
        ),
    )
    conn.commit()


def build_processed_destination(processed_dir: Path, input_root: Path, image_path: Path) -> Path:
    try:
        relative = image_path.relative_to(input_root)
    except ValueError:
        relative = Path(image_path.name)
    return processed_dir / relative


def ensure_unique_destination(destination: Path) -> Path:
    if not destination.exists():
        return destination

    stem = destination.stem
    suffix = destination.suffix
    parent = destination.parent
    counter = 1
    while True:
        candidate = parent / f"{stem}_{counter}{suffix}"
        if not candidate.exists():
            return candidate
        counter += 1


def move_processed_file(processed_dir: Path, input_root: Path, image_path: Path) -> Path:
    destination = build_processed_destination(processed_dir, input_root, image_path)
    destination.parent.mkdir(parents=True, exist_ok=True)
    destination = ensure_unique_destination(destination)
    shutil.move(str(image_path), str(destination))
    return destination


def export_to_xlsx(conn: sqlite3.Connection, xlsx_path: Path) -> None:
    rows = conn.execute(
        """
        SELECT
            path, file_name, folder_name, size_bytes, date_exif, gps_lat, gps_lon,
            scene_type, summary, key_elements, visible_text, mood, category, confidence,
            title, facebook_caption, instagram_caption,
            facebook_direct, facebook_emotional, instagram_direct, instagram_emotional,
            hashtags, tone, recommended_variant, editorial_notes,
            status, error, processed_at
        FROM photos
        ORDER BY processed_at DESC, path ASC
        """
    ).fetchall()

    wb = Workbook()
    ws = wb.active
    ws.title = "publicaciones"

    headers = [
        "path",
        "file_name",
        "folder_name",
        "size_bytes",
        "date_exif",
        "gps_lat",
        "gps_lon",
        "scene_type",
        "summary",
        "key_elements",
        "visible_text",
        "mood",
        "category",
        "confidence",
        "title",
        "facebook_caption",
        "instagram_caption",
        "facebook_direct",
        "facebook_emotional",
        "instagram_direct",
        "instagram_emotional",
        "hashtags",
        "tone",
        "recommended_variant",
        "editorial_notes",
        "status",
        "error",
        "processed_at",
    ]
    ws.append(headers)

    for cell in ws[1]:
        cell.font = Font(bold=True)

    for row in rows:
        ws.append([row[h] for h in headers])

    ws.freeze_panes = "A2"

    widths = {
        "A": 60, "B": 28, "C": 22, "D": 12, "E": 22,
        "F": 12, "G": 12, "H": 18, "I": 45, "J": 35,
        "K": 25, "L": 18, "M": 18, "N": 10, "O": 24,
        "P": 50, "Q": 50, "R": 50, "S": 50, "T": 50,
        "U": 50, "V": 35, "W": 18, "X": 16, "Y": 35,
        "Z": 12, "AA": 40, "AB": 22,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    wb.save(xlsx_path)


def main() -> int:
    args = parse_args()

    input_dir = Path(args.input)
    output_dir = Path(args.output_dir)

    if not input_dir.is_dir():
        print(f"No existe la carpeta de entrada: {input_dir}", file=sys.stderr)
        return 1

    ensure_dirs(output_dir)
    db_path = output_dir / args.db_name
    xlsx_path = output_dir / args.xlsx_name

    processed_dir = None
    if args.move_processed:
        processed_dir = Path(args.processed_dir) if args.processed_dir.strip() else (output_dir / "analizadas")
        processed_dir.mkdir(parents=True, exist_ok=True)

    writer_model = args.writer_model.strip() or args.vision_model.strip()
    brand_style = load_style(args.style_file)
    conn = init_db(db_path)

    all_images = list_images(input_dir, args.recursive)
    pending_images = [p for p in all_images if should_process(conn, p, force=args.force)]
    total_pending = len(pending_images)
    total_batches = (total_pending + args.batch_size - 1) // args.batch_size if total_pending else 0

    print(f"Total imágenes encontradas: {len(all_images)}")
    print(f"Pendientes de procesar: {total_pending}")
    print(f"Tamaño de lote: {args.batch_size}")
    print(f"Lotes previstos: {total_batches}")
    print(f"DB: {db_path}")
    print(f"XLSX: {xlsx_path}")
    if processed_dir is not None:
        print(f"Analizadas: {processed_dir}")
    print("-" * 60)

    processed_counter = 0

    for batch_index in range(total_batches):
        batch_start = batch_index * args.batch_size
        batch_end = batch_start + args.batch_size
        batch = pending_images[batch_start:batch_end]

        print(f"Lote {batch_index + 1}/{total_batches} -> {len(batch)} imágenes")

        for image_path in batch:
            processed_counter += 1
            try:
                print(f"[{processed_counter}/{total_pending}] Analizando: {image_path}")
                metadata = extract_image_metadata(image_path)
                image_b64 = image_to_base64(image_path)

                analysis_prompt = build_analysis_prompt(
                    image_path=image_path,
                    metadata=metadata,
                    folder_context=args.folder_context,
                )
                analysis = ollama_generate(
                    ollama_url=args.ollama_url,
                    model=args.vision_model,
                    prompt=analysis_prompt,
                    schema=ANALYSIS_SCHEMA,
                    images_b64=[image_b64],
                    keep_alive=args.keep_alive,
                    temperature=args.temperature,
                )
                analysis = normalize_analysis_fields(analysis)

                post = generate_post_texts(
                    ollama_url=args.ollama_url,
                    model=writer_model,
                    analysis=analysis,
                    image_path=image_path,
                    style_text=brand_style,
                    folder_context=args.folder_context,
                    keep_alive=args.keep_alive,
                    temperature=args.temperature,
                )

                save_result(conn, image_path, analysis, post)

                if processed_dir is not None:
                    moved_to = move_processed_file(
                        processed_dir=processed_dir,
                        input_root=input_dir,
                        image_path=image_path,
                    )
                    print(f"   OK -> movida a: {moved_to}")
                else:
                    print("   OK")

            except Exception as exc:
                error_text = f"{type(exc).__name__}: {exc}"
                save_error(conn, image_path, error_text)
                print(f"   ERROR: {error_text}", file=sys.stderr)

        export_to_xlsx(conn, xlsx_path)
        print("-" * 60)
    print("-" * 60)
    print("Proceso terminado.")
    print(f"SQLite: {db_path}")
    print(f"Excel:  {xlsx_path}")
    if processed_dir is not None:
        print(f"Analizadas: {processed_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
