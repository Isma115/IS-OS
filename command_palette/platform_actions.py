from __future__ import annotations

import os
import platform
import subprocess
from pathlib import Path
import unicodedata
import re


def open_path(path: str | Path) -> None:
    target = str(Path(path).expanduser())
    system = platform.system()
    if system == "Darwin":
        subprocess.Popen(["open", target])
    elif system == "Windows":
        os.startfile(target)  # type: ignore[attr-defined]
    else:
        subprocess.Popen(["xdg-open", target])


def open_application(application: str) -> None:
    app = application.strip()
    maybe_path = Path(app).expanduser()
    if maybe_path.exists():
        open_path(maybe_path)
        return

    system = platform.system()

    if system == "Darwin":
        subprocess.Popen(["open", "-a", app])
        return

    if system == "Windows":
        os.startfile(app)  # type: ignore[attr-defined]
        return

    subprocess.Popen([app])


def close_application(application: str) -> bool:
    app = application.strip()
    system = platform.system()

    if system == "Darwin":
        return _close_macos_application(app)

    if system == "Windows":
        subprocess.Popen(["taskkill", "/IM", app, "/T"])
        return True

    subprocess.Popen(["pkill", "-x", app])
    return True


def _close_macos_application(application: str) -> bool:
    try:
        from AppKit import NSWorkspace
    except Exception:
        return _close_macos_application_with_osascript(application)

    wanted_path = str(Path(application).expanduser()) if application else ""
    wanted_name = _normalize(application)
    closed = False

    for app in NSWorkspace.sharedWorkspace().runningApplications():
        try:
            name = str(app.localizedName() or "")
            url = app.bundleURL()
            path = str(url.path()) if url is not None else ""
        except Exception:
            continue

        if path and wanted_path and Path(path) == Path(wanted_path):
            closed = bool(app.terminate()) or closed
            continue
        if wanted_name and _normalize(name) == wanted_name:
            closed = bool(app.terminate()) or closed

    if closed:
        return True
    return _close_macos_application_with_osascript(application)


def _close_macos_application_with_osascript(application: str) -> bool:
    name = Path(application).stem if application.endswith(".app") else application
    if not name:
        return False
    result = subprocess.run(
        ["osascript", "-e", f'tell application "{name}" to quit'],
        check=False,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    return result.returncode == 0


def _normalize(value: str) -> str:
    without_accents = "".join(
        char
        for char in unicodedata.normalize("NFKD", value.lower())
        if not unicodedata.combining(char)
    )
    return re.sub(r"[\s._-]+", " ", without_accents).strip()
