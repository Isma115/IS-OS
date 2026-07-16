from __future__ import annotations

import subprocess
import sys
import time
import tkinter as tk
from dataclasses import dataclass
from pathlib import Path


class ScreenCaptureError(RuntimeError):
    pass


@dataclass(frozen=True)
class CaptureRegion:
    x: int
    y: int
    width: int
    height: int


def select_and_capture(root: tk.Misc, palette: tk.Misc | None, destination: Path) -> CaptureRegion | None:
    """Let the user drag a region, keeping the command palette out of the image."""
    if palette is not None:
        palette.withdraw()
    try:
        region = _select_region(root)
        if region is None:
            return None
        # Flush the overlay removal before asking macOS for the screenshot. The
        # compositor can otherwise reuse one frame containing the gray layer.
        _wait_for_overlay_to_disappear(root)
        _capture_macos(region, destination)
        return region
    finally:
        if palette is not None:
            palette.deiconify()
            palette.lift()
            palette.focus_force()


def _select_region(root: tk.Misc) -> CaptureRegion | None:
    overlay = tk.Toplevel(root)
    overlay.withdraw()
    overlay.overrideredirect(True)
    overlay.attributes("-topmost", True)
    overlay.attributes("-alpha", 0.26)
    width = overlay.winfo_screenwidth()
    height = overlay.winfo_screenheight()
    overlay.geometry(f"{width}x{height}+0+0")
    overlay.configure(bg="#000000")

    canvas = tk.Canvas(overlay, bg="#000000", highlightthickness=0, cursor="crosshair")
    canvas.pack(fill=tk.BOTH, expand=True)
    result: dict[str, CaptureRegion | None] = {"region": None}
    start: dict[str, int | None] = {"x": None, "y": None}
    rectangle: dict[str, int | None] = {"id": None}

    def cancel(_event=None) -> None:
        overlay.destroy()

    def start_selection(event) -> None:
        start["x"] = event.x_root
        start["y"] = event.y_root
        rectangle["id"] = canvas.create_rectangle(event.x, event.y, event.x, event.y, outline="#8ab4f8", width=3)

    def update_selection(event) -> None:
        if start["x"] is None or rectangle["id"] is None:
            return
        canvas.coords(rectangle["id"], start["x"], start["y"], event.x_root, event.y_root)

    def finish_selection(event) -> None:
        if start["x"] is None or start["y"] is None:
            cancel()
            return
        left = min(start["x"], event.x_root)
        top = min(start["y"], event.y_root)
        capture_width = abs(event.x_root - start["x"])
        capture_height = abs(event.y_root - start["y"])
        if capture_width >= 4 and capture_height >= 4:
            result["region"] = CaptureRegion(left, top, capture_width, capture_height)
        # Make the overlay fully transparent before destroying it. This avoids
        # a stale translucent frame being captured by macOS' screencapture.
        try:
            overlay.attributes("-alpha", 0.0)
            overlay.update_idletasks()
        except tk.TclError:
            pass
        overlay.destroy()

    canvas.bind("<ButtonPress-1>", start_selection)
    canvas.bind("<B1-Motion>", update_selection)
    canvas.bind("<ButtonRelease-1>", finish_selection)
    overlay.bind("<Escape>", cancel)
    overlay.deiconify()
    overlay.focus_force()
    overlay.grab_set()
    overlay.wait_window()
    return result["region"]


def _wait_for_overlay_to_disappear(root: tk.Misc) -> None:
    """Let Tk and the macOS compositor commit the overlay removal."""
    try:
        root.update_idletasks()
        root.update()
    except tk.TclError:
        return
    time.sleep(0.25)
    try:
        root.update_idletasks()
    except tk.TclError:
        pass


def _capture_macos(region: CaptureRegion, destination: Path) -> None:
    if sys.platform != "darwin":
        raise ScreenCaptureError("La captura de área está implementada actualmente para macOS.")
    destination.parent.mkdir(parents=True, exist_ok=True)
    command = [
        "screencapture",
        "-x",
        "-R",
        f"{region.x},{region.y},{region.width},{region.height}",
        str(destination),
    ]
    try:
        completed = subprocess.run(command, capture_output=True, text=True, check=False)
    except OSError as exc:
        raise ScreenCaptureError(f"No se pudo iniciar la captura de pantalla: {exc}") from exc
    if completed.returncode != 0 or not destination.exists() or destination.stat().st_size == 0:
        detail = completed.stderr.strip() or "Concede permiso de Grabación de pantalla a IS-OS o al Terminal."
        raise ScreenCaptureError(f"No se pudo capturar el área seleccionada. {detail}")
