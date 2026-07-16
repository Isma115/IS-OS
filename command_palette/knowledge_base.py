from __future__ import annotations

import json
import re
import shutil
import unicodedata
from datetime import UTC, datetime
from pathlib import Path
from typing import Any


class KnowledgeBaseError(ValueError):
    pass


class KnowledgeImageStore:
    """Stores captured images and their human-readable knowledge-base names."""

    def __init__(self, root: Path) -> None:
        self.root = root
        self.images_dir = root / "images"
        self.index_path = root / "images.json"

    def save_capture(self, source: Path, name: str, region: tuple[int, int, int, int]) -> dict[str, Any]:
        display_name = name.strip()
        if not display_name:
            raise KnowledgeBaseError("Debes indicar un nombre para la imagen.")
        if len(display_name) > 120:
            raise KnowledgeBaseError("El nombre de la imagen no puede superar 120 caracteres.")
        if not source.exists() or source.stat().st_size == 0:
            raise KnowledgeBaseError("La captura no se ha podido generar.")

        self.images_dir.mkdir(parents=True, exist_ok=True)
        stem = _safe_filename(display_name)
        destination = self._available_destination(stem)
        shutil.copy2(source, destination)
        x, y, width, height = region
        item = {
            "id": destination.stem,
            "name": display_name,
            "filename": str(destination.relative_to(self.root)),
            "captured_at": datetime.now(UTC).isoformat(),
            "region": {"x": x, "y": y, "width": width, "height": height},
        }
        data = self._read_index()
        data["images"].append(item)
        self._write_index(data)
        return item

    def list_images(self) -> list[dict[str, Any]]:
        return list(self._read_index()["images"])

    def find_image(self, image_id: str) -> dict[str, Any] | None:
        key = image_id.strip().casefold()
        if not key:
            return None
        images = self.list_images()
        return next((item for item in reversed(images) if str(item.get("id", "")).casefold() == key), None)

    def _available_destination(self, stem: str) -> Path:
        destination = self.images_dir / f"{stem}.png"
        suffix = 2
        while destination.exists():
            destination = self.images_dir / f"{stem}-{suffix}.png"
            suffix += 1
        return destination

    def _read_index(self) -> dict[str, Any]:
        if not self.index_path.exists():
            return {"version": 1, "images": []}
        try:
            data = json.loads(self.index_path.read_text(encoding="utf-8"))
        except json.JSONDecodeError as exc:
            raise KnowledgeBaseError(f"El índice de imágenes no contiene JSON válido: {exc}") from exc
        if not isinstance(data, dict) or not isinstance(data.get("images"), list):
            raise KnowledgeBaseError("El índice de imágenes tiene un formato no válido.")
        return data

    def _write_index(self, data: dict[str, Any]) -> None:
        self.root.mkdir(parents=True, exist_ok=True)
        temporary = self.index_path.with_suffix(".tmp")
        temporary.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        temporary.replace(self.index_path)


def _safe_filename(value: str) -> str:
    normalized = unicodedata.normalize("NFKD", value)
    ascii_value = "".join(character for character in normalized if not unicodedata.combining(character))
    stem = re.sub(r"[^A-Za-z0-9._-]+", "-", ascii_value).strip(".-_").lower()
    return stem[:80] or "captura"
