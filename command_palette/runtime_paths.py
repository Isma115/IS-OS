from __future__ import annotations

import os
import shutil
import sys
from pathlib import Path


APP_NAME = "IS-OS"


def resource_root() -> Path:
    """Return the read-only directory containing the bundled application files."""
    bundled_root = getattr(sys, "_MEIPASS", None)
    if bundled_root:
        return Path(bundled_root).resolve()
    return Path(__file__).resolve().parent.parent


def writable_root(resources: Path | None = None) -> Path:
    """Return the directory used for mutable user data.

    A source checkout keeps the historical layout so development and tests are
    unchanged. A frozen macOS app stores its state in Application Support,
    because an app copied to /Applications must not write into its own bundle.
    """
    configured = os.environ.get("IS_OS_DATA_ROOT", "").strip()
    if configured:
        return Path(configured).expanduser().resolve()

    resources = (resources or resource_root()).resolve()
    if not getattr(sys, "frozen", False):
        return resources

    if sys.platform == "darwin":
        return (Path.home() / "Library" / "Application Support" / APP_NAME).resolve()
    if sys.platform.startswith("win"):
        base = os.environ.get("APPDATA") or str(Path.home() / "AppData" / "Roaming")
        return (Path(base) / APP_NAME).resolve()
    return (Path(os.environ.get("XDG_DATA_HOME", Path.home() / ".local" / "share")) / APP_NAME).resolve()


def initialize_writable_root(resources: Path, destination: Path) -> None:
    """Seed mutable data from the bundle without overwriting user changes."""
    resources = resources.resolve()
    destination = destination.resolve()
    if resources == destination:
        return

    source_data = resources / "data"
    if not source_data.is_dir():
        destination.mkdir(parents=True, exist_ok=True)
        return

    for source in source_data.rglob("*"):
        if not source.is_file():
            continue
        target = destination / "data" / source.relative_to(source_data)
        if target.exists():
            continue
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source, target)
