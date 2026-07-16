from __future__ import annotations

import subprocess
import sys
import tempfile
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any


class ImageMatchError(RuntimeError):
    pass


@dataclass(frozen=True)
class ImageMatch:
    center_x: int
    center_y: int
    score: float
    scale: float


def click_image_on_screen(
    template_path: Path,
    *,
    confidence: float,
    mouse: Any,
    logical_screen_size: tuple[int, int],
    button,
    clicks: int,
) -> ImageMatch:
    """Find a knowledge-base image in the current screen and click its center."""
    if not 0.1 <= confidence <= 1.0:
        raise ImageMatchError("La confianza debe estar entre 0.1 y 1.0.")
    if not template_path.exists():
        raise ImageMatchError(f"No se encuentra la imagen de conocimiento: {template_path}")
    with tempfile.TemporaryDirectory(prefix="is-os-busqueda-imagen-") as directory:
        screenshot_path = Path(directory) / "pantalla.png"
        _capture_screen_macos(screenshot_path)
        screen, template, cv2 = _read_images(screenshot_path, template_path)
        match = find_template(screen, template, cv2)

    if match.score < confidence:
        raise ImageMatchError(
            f"La imagen no se encontró con la confianza requerida ({match.score:.0%} < {confidence:.0%})."
        )
    screen_height, screen_width = screen.shape[:2]
    logical_width, logical_height = logical_screen_size
    if logical_width <= 0 or logical_height <= 0:
        raise ImageMatchError("No se pudo obtener el tamaño de la pantalla.")
    target = (
        round(match.center_x * logical_width / screen_width),
        round(match.center_y * logical_height / screen_height),
    )
    try:
        mouse.position = target
        # macOS can apply the pointer move asynchronously. Give it a moment
        # before sending the button event, otherwise the click may be emitted
        # at the previous position.
        time.sleep(0.08)
        actual_position = mouse.position
        if actual_position is not None and (
            abs(int(actual_position[0]) - target[0]) > 4
            or abs(int(actual_position[1]) - target[1]) > 4
        ):
            raise ImageMatchError(
                f"El puntero no llegó a la coincidencia ({target[0]}, {target[1]}). "
                "Concede permiso de Accesibilidad a IS-OS o al Terminal."
            )
        mouse.click(button, clicks)
        time.sleep(0.08)
    except ImageMatchError:
        raise
    except Exception as exc:
        raise ImageMatchError(f"No se pudo hacer clic en la coincidencia: {exc}") from exc
    return match


def find_template(screen, template, cv2_module=None) -> ImageMatch:
    """Return the best template match, including small UI-scale variations."""
    cv2 = cv2_module or _cv2()
    screen_gray = _to_gray(screen, cv2)
    template_gray = _to_gray(template, cv2)
    best: ImageMatch | None = None
    for scale in (1.0, 0.5, 0.6, 0.7, 0.8, 0.9, 1.1, 1.2, 1.3, 1.4, 1.5, 1.6, 2.0):
        candidate = template_gray if scale == 1.0 else cv2.resize(template_gray, None, fx=scale, fy=scale, interpolation=cv2.INTER_AREA if scale < 1 else cv2.INTER_CUBIC)
        candidate_height, candidate_width = candidate.shape[:2]
        screen_height, screen_width = screen_gray.shape[:2]
        if candidate_width < 3 or candidate_height < 3 or candidate_width > screen_width or candidate_height > screen_height:
            continue
        result = cv2.matchTemplate(screen_gray, candidate, cv2.TM_CCOEFF_NORMED)
        _minimum, score, _min_location, location = cv2.minMaxLoc(result)
        match = ImageMatch(
            center_x=location[0] + candidate_width // 2,
            center_y=location[1] + candidate_height // 2,
            score=float(score),
            scale=scale,
        )
        if best is None or match.score > best.score:
            best = match
    if best is None:
        raise ImageMatchError("La imagen de referencia no cabe en la pantalla actual.")
    return best


def _capture_screen_macos(destination: Path) -> None:
    if sys.platform != "darwin":
        raise ImageMatchError("La búsqueda visual de imágenes está implementada actualmente para macOS.")
    completed = subprocess.run(["screencapture", "-x", str(destination)], capture_output=True, text=True, check=False)
    if completed.returncode != 0 or not destination.exists() or destination.stat().st_size == 0:
        detail = completed.stderr.strip() or "Concede permiso de Grabación de pantalla a IS-OS o al Terminal."
        raise ImageMatchError(f"No se pudo leer la pantalla actual. {detail}")


def _read_images(screenshot_path: Path, template_path: Path):
    cv2 = _cv2()
    screen = cv2.imread(str(screenshot_path), cv2.IMREAD_COLOR)
    template = cv2.imread(str(template_path), cv2.IMREAD_COLOR)
    if screen is None:
        raise ImageMatchError("No se pudo interpretar la captura de pantalla.")
    if template is None:
        raise ImageMatchError(f"No se pudo interpretar la imagen de referencia: {template_path.name}")
    return screen, template, cv2


def _to_gray(image, cv2):
    return image if len(image.shape) == 2 else cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)


def _cv2():
    try:
        import cv2
    except ImportError as exc:
        raise ImageMatchError("Falta OpenCV. Ejecuta 'pip install -r requirements.txt'.") from exc
    return cv2
