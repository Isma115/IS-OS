"""Local file conversion command with format-specific backends."""

from __future__ import annotations

import csv
from html import escape
from html.parser import HTMLParser
import io
import json
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
from typing import Any
import unicodedata

from command_palette.models import ParameterSuggestion


_IMAGE_INPUT_FORMATS = frozenset({"bmp", "gif", "ico", "jpg", "png", "tiff", "webp"})
_IMAGE_OUTPUT_FORMATS = frozenset({"bmp", "gif", "ico", "jpg", "pdf", "png", "tiff", "webp"})
_PIL_OUTPUT_FORMATS = {
    "bmp": "BMP",
    "gif": "GIF",
    "ico": "ICO",
    "jpg": "JPEG",
    "png": "PNG",
    "tiff": "TIFF",
    "webp": "WEBP",
}
_MEDIA_FORMATS = frozenset(
    {
        "aac",
        "aiff",
        "avi",
        "flac",
        "m4a",
        "mkv",
        "mov",
        "mp3",
        "mp4",
        "mpeg",
        "ogg",
        "opus",
        "wav",
        "webm",
        "wmv",
    }
)
_INTERNAL_TEXT_FORMATS = frozenset({"csv", "html", "json", "md", "tsv", "txt", "xlsx"})
_OFFICE_FORMATS = frozenset({"doc", "docx", "odp", "ods", "odt", "pdf", "ppt", "pptx", "rtf", "xls", "xlsm"})
_FORMAT_ALIASES = {
    "auto": "auto",
    "automatico": "auto",
    "autodetectar": "auto",
    "detectado": "auto",
    "detectar": "auto",
    "excel": "xlsx",
    "hojadecalculo": "xlsx",
    "jpeg": "jpg",
    "jpe": "jpg",
    "markdown": "md",
    "plaintext": "txt",
    "text": "txt",
    "textoplano": "txt",
    "texto": "txt",
    "tif": "tiff",
}


class _Table:
    __slots__ = ("headers", "rows")

    def __init__(self, headers: tuple[str, ...], rows: tuple[tuple[Any, ...], ...]) -> None:
        self.headers = headers
        self.rows = rows


class _HTMLTextExtractor(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.parts: list[str] = []

    def handle_starttag(self, tag: str, attrs) -> None:
        if tag.casefold() in {"br", "div", "li", "p", "tr"}:
            self.parts.append("\n")

    def handle_data(self, data: str) -> None:
        self.parts.append(data)

    def text(self) -> str:
        return re.sub(r"\n{3,}", "\n\n", "".join(self.parts)).strip()


def execute(command_id, parameters, raw_text, context):
    if command_id != "convert_file":
        raise ValueError(f"Comando no soportado: {command_id}")
    return _convert_file(
        parameters["archivo"],
        parameters["formato_origen"],
        parameters["formato_destino"],
    )


def suggest(command_id, parameters, raw_text, context):
    if command_id != "convert_file":
        return []

    query = parameters.get("archivo", "").strip()
    if not query or Path(query).expanduser().is_file():
        return []
    store = getattr(context, "favorite_paths", None)
    if store is None:
        return []
    return [
        ParameterSuggestion(
            parameter="archivo",
            value=match.path,
            label=Path(match.path).name,
            description=match.path,
            score=match.score,
        )
        for match in store.match_referenced_paths(query, kind="file", limit=6, min_score=0.35)
    ]


def _convert_file(value: str, source_value: str, target_value: str) -> str:
    source = Path(value).expanduser().resolve()
    if not source.exists():
        raise FileNotFoundError(f"No existe el archivo: {source}")
    if not source.is_file():
        raise IsADirectoryError(f"No es un archivo: {source}")

    detected_format = _format_from_path(source)
    source_format = _normalize_format(source_value, allow_auto=True)
    target_format = _normalize_format(target_value)
    if source_format == "auto":
        source_format = detected_format
    elif source_format != detected_format:
        raise ValueError(
            f"El formato de origen indicado ({source_format}) no coincide con la extensión "
            f"del archivo ({detected_format}). Usa 'auto' para detectarlo."
        )
    if source_format == target_format:
        raise ValueError("El formato de origen y el formato de destino son el mismo.")

    destination = _next_destination(source, target_format)
    try:
        _convert(source, destination, source_format, target_format)
        if not destination.is_file():
            raise RuntimeError("El conversor terminó sin generar el archivo de destino.")
    except Exception:
        destination.unlink(missing_ok=True)
        raise

    return (
        f"Archivo convertido: {source.name}\n"
        f"Formato: {source_format.upper()} → {target_format.upper()}\n"
        f"Destino: {destination}"
    )


def _convert(source: Path, destination: Path, source_format: str, target_format: str) -> None:
    if source_format in _IMAGE_INPUT_FORMATS:
        if target_format not in _IMAGE_OUTPUT_FORMATS:
            raise ValueError(
                f"No se puede convertir una imagen {source_format.upper()} directamente a {target_format.upper()}."
            )
        _convert_image(source, destination, target_format)
        return
    if target_format in _IMAGE_OUTPUT_FORMATS - {"pdf"}:
        raise ValueError(
            f"La conversión a imagen {target_format.upper()} solo admite archivos de imagen como origen."
        )
    if source_format in _MEDIA_FORMATS or target_format in _MEDIA_FORMATS:
        _convert_media(source, destination)
        return
    if source_format in _OFFICE_FORMATS or target_format in _OFFICE_FORMATS:
        _convert_with_libreoffice(source, destination, target_format)
        return
    if source_format in _INTERNAL_TEXT_FORMATS and target_format in _INTERNAL_TEXT_FORMATS:
        _convert_textual(source, destination, source_format, target_format)
        return
    raise ValueError(
        f"No hay un conversor local para {source_format.upper()} → {target_format.upper()}. "
        "Se admiten imágenes, texto/tablas, documentos mediante LibreOffice y audio/vídeo mediante FFmpeg."
    )


def _convert_image(source: Path, destination: Path, target_format: str) -> None:
    try:
        from PIL import Image
    except ModuleNotFoundError as exc:
        raise RuntimeError("Falta Pillow para convertir imágenes. Instálalo con: pip install Pillow") from exc

    with Image.open(source) as image:
        image.load()
        if target_format in {"jpg", "pdf"}:
            image = _image_without_alpha(image, Image)
        if target_format == "jpg":
            image.save(destination, format="JPEG", quality=95, optimize=True)
        elif target_format == "pdf":
            image.save(destination, format="PDF", resolution=100.0)
        else:
            image.save(destination, format=_PIL_OUTPUT_FORMATS[target_format])


def _image_without_alpha(image, image_module):
    if image.mode in {"RGBA", "LA"} or "transparency" in image.info:
        rgba = image.convert("RGBA")
        background = image_module.new("RGB", rgba.size, "white")
        background.paste(rgba, mask=rgba.getchannel("A"))
        return background
    return image.convert("RGB")


def _convert_textual(source: Path, destination: Path, source_format: str, target_format: str) -> None:
    text, table = _read_textual_source(source, source_format)
    if target_format in {"csv", "tsv"}:
        _write_delimited(destination, table or _Table(("texto",), ((text or "",),)), target_format)
        return
    if target_format == "xlsx":
        _write_xlsx(destination, table or _Table(("texto",), ((text or "",),)))
        return
    if target_format == "json":
        data = _table_to_json(table) if table is not None else {"texto": text or ""}
        destination.write_text(json.dumps(data, ensure_ascii=False, indent=2, default=str) + "\n", encoding="utf-8")
        return
    if target_format == "html":
        output = _table_to_html(table) if table is not None else _text_to_html(text or "")
        destination.write_text(output, encoding="utf-8")
        return
    if table is not None:
        output = _table_to_markdown(table) if target_format == "md" else _table_to_delimited(table, "\t")
    else:
        output = text or ""
    destination.write_text(output, encoding="utf-8")


def _read_textual_source(source: Path, source_format: str) -> tuple[str | None, _Table | None]:
    if source_format in {"csv", "tsv"}:
        return None, _read_delimited(source, source_format)
    if source_format == "json":
        try:
            return None, _table_from_json(json.loads(_read_text(source)))
        except json.JSONDecodeError as exc:
            raise ValueError(f"El archivo JSON no es válido: {exc}") from exc
    if source_format == "xlsx":
        return None, _read_xlsx(source)

    text = _read_text(source)
    if source_format == "html":
        parser = _HTMLTextExtractor()
        parser.feed(text)
        parser.close()
        text = parser.text()
    return text, None


def _read_delimited(source: Path, source_format: str) -> _Table:
    reader = csv.reader(io.StringIO(_read_text(source)), delimiter="," if source_format == "csv" else "\t")
    return _table_from_rows(list(reader))


def _read_xlsx(source: Path) -> _Table:
    try:
        from openpyxl import load_workbook
    except ModuleNotFoundError as exc:
        raise RuntimeError("Falta openpyxl para convertir hojas de cálculo. Instálalo con: pip install openpyxl") from exc

    workbook = load_workbook(source, read_only=True, data_only=True)
    try:
        worksheet = workbook.active
        return _table_from_rows([list(row) for row in worksheet.iter_rows(values_only=True)])
    finally:
        workbook.close()


def _write_delimited(destination: Path, table: _Table, target_format: str) -> None:
    with destination.open("w", encoding="utf-8", newline="") as stream:
        writer = csv.writer(stream, delimiter="," if target_format == "csv" else "\t")
        if table.headers:
            writer.writerow(table.headers)
        writer.writerows(table.rows)


def _write_xlsx(destination: Path, table: _Table) -> None:
    try:
        from openpyxl import Workbook
    except ModuleNotFoundError as exc:
        raise RuntimeError("Falta openpyxl para convertir hojas de cálculo. Instálalo con: pip install openpyxl") from exc

    workbook = Workbook()
    try:
        worksheet = workbook.active
        worksheet.title = "Convertido"
        if table.headers:
            worksheet.append(list(table.headers))
        for row in table.rows:
            worksheet.append(list(row))
        workbook.save(destination)
    finally:
        workbook.close()


def _table_from_rows(rows: list[list[Any]]) -> _Table:
    if not rows:
        return _Table((), ())
    headers = _normalise_headers(rows[0])
    width = len(headers)
    values = tuple(tuple(row[:width]) + ("",) * max(0, width - len(row)) for row in rows[1:])
    return _Table(headers, values)


def _table_from_json(data: Any) -> _Table:
    if isinstance(data, list) and all(isinstance(item, dict) for item in data):
        headers: list[str] = []
        for item in data:
            for key in item:
                if str(key) not in headers:
                    headers.append(str(key))
        return _Table(
            tuple(headers),
            tuple(tuple(item.get(header, "") for header in headers) for item in data),
        )
    if isinstance(data, dict):
        return _Table(("clave", "valor"), tuple((key, value) for key, value in data.items()))
    if isinstance(data, list):
        return _Table(("valor",), tuple((item,) for item in data))
    return _Table(("valor",), ((data,),))


def _normalise_headers(values: list[Any]) -> tuple[str, ...]:
    counts: dict[str, int] = {}
    result: list[str] = []
    for index, value in enumerate(values, start=1):
        base = str(value).strip() if value is not None else ""
        base = base or f"columna_{index}"
        key = base.casefold()
        counts[key] = counts.get(key, 0) + 1
        result.append(base if counts[key] == 1 else f"{base}_{counts[key]}")
    return tuple(result)


def _table_to_json(table: _Table) -> list[dict[str, Any]]:
    return [
        {header: row[index] if index < len(row) else "" for index, header in enumerate(table.headers)}
        for row in table.rows
    ]


def _table_to_delimited(table: _Table, delimiter: str) -> str:
    output = io.StringIO()
    writer = csv.writer(output, delimiter=delimiter)
    if table.headers:
        writer.writerow(table.headers)
    writer.writerows(table.rows)
    return output.getvalue()


def _table_to_markdown(table: _Table) -> str:
    if not table.headers:
        return ""
    headers = [str(value).replace("|", "\\|") for value in table.headers]
    lines = ["| " + " | ".join(headers) + " |", "| " + " | ".join("---" for _ in headers) + " |"]
    for row in table.rows:
        values = [str(row[index] if index < len(row) else "").replace("|", "\\|") for index in range(len(headers))]
        lines.append("| " + " | ".join(values) + " |")
    return "\n".join(lines) + "\n"


def _table_to_html(table: _Table) -> str:
    headers = "".join(f"<th>{escape(str(header))}</th>" for header in table.headers)
    body = "".join(
        "<tr>" + "".join(f"<td>{escape(str(value))}</td>" for value in row) + "</tr>"
        for row in table.rows
    )
    return (
        "<!doctype html>\n<html><head><meta charset=\"utf-8\"><title>Convertido</title></head>"
        f"<body><table><thead><tr>{headers}</tr></thead><tbody>{body}</tbody></table></body></html>\n"
    )


def _text_to_html(text: str) -> str:
    return (
        "<!doctype html>\n<html><head><meta charset=\"utf-8\"><title>Convertido</title></head>"
        f"<body><pre>{escape(text)}</pre></body></html>\n"
    )


def _read_text(source: Path) -> str:
    raw = source.read_bytes()
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise ValueError(f"No se pudo leer como texto: {source}")


def _convert_media(source: Path, destination: Path) -> None:
    ffmpeg = shutil.which("ffmpeg")
    if ffmpeg is None:
        raise RuntimeError("No se encontró FFmpeg para convertir audio o vídeo. Instálalo y vuelve a intentarlo.")
    _run_external([ffmpeg, "-hide_banner", "-loglevel", "error", "-n", "-i", str(source), str(destination)], "FFmpeg")


def _convert_with_libreoffice(source: Path, destination: Path, target_format: str) -> None:
    soffice = _find_libreoffice()
    if soffice is None:
        raise RuntimeError(
            "No se encontró LibreOffice para convertir documentos. Instálalo o añade 'soffice' al PATH."
        )
    with tempfile.TemporaryDirectory(prefix="is-os-convert-", dir=destination.parent) as output_dir:
        temporary_directory = Path(output_dir)
        _run_external(
            [str(soffice), "--headless", "--convert-to", target_format, "--outdir", output_dir, str(source)],
            "LibreOffice",
        )
        expected = temporary_directory / f"{source.stem}.{target_format}"
        candidates = [expected] if expected.is_file() else list(temporary_directory.glob(f"*.{target_format}"))
        if not candidates:
            raise RuntimeError(f"LibreOffice no generó un archivo {target_format.upper()}.")
        shutil.move(str(candidates[0]), destination)


def _find_libreoffice() -> Path | None:
    candidates = [
        shutil.which("soffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/Applications/OpenOffice.app/Contents/MacOS/soffice",
    ]
    return next((Path(candidate) for candidate in candidates if candidate and Path(candidate).is_file()), None)


def _run_external(command: list[str], tool_name: str) -> None:
    try:
        result = subprocess.run(command, capture_output=True, text=True, timeout=600)
    except subprocess.TimeoutExpired as exc:
        raise RuntimeError(f"{tool_name} tardó demasiado en convertir el archivo.") from exc
    except OSError as exc:
        raise RuntimeError(f"No se pudo iniciar {tool_name}: {exc}") from exc
    if result.returncode == 0:
        return
    detail = (result.stderr or result.stdout or "error desconocido").strip()
    raise RuntimeError(f"{tool_name} no pudo convertir el archivo: {detail[:800]}")


def _format_from_path(path: Path) -> str:
    suffix = path.suffix.strip()
    if not suffix:
        raise ValueError("El archivo no tiene extensión; indica un archivo con formato reconocible.")
    return _normalize_format(suffix)


def _normalize_format(value: str, *, allow_auto: bool = False) -> str:
    raw = "".join(
        character
        for character in unicodedata.normalize("NFKD", str(value or "").strip().casefold())
        if not unicodedata.combining(character)
    ).lstrip(".")
    key = re.sub(r"[\s._-]+", "", raw)
    normalized = _FORMAT_ALIASES.get(key, raw)
    if normalized == "auto" and allow_auto:
        return normalized
    if normalized == "auto" or not re.fullmatch(r"[a-z0-9]{1,12}", normalized):
        raise ValueError(f"Formato no válido: {value!r}")
    return normalized


def _next_destination(source: Path, target_format: str) -> Path:
    base = source.with_name(f"{source.stem}_convertido")
    destination = base.with_suffix(f".{target_format}")
    index = 2
    while destination.exists():
        destination = source.with_name(f"{source.stem}_convertido_{index}.{target_format}")
        index += 1
    return destination
