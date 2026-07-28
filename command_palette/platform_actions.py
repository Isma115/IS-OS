from __future__ import annotations

import os
import platform
import shutil
import subprocess
import sys
from urllib.parse import urlencode, urlparse
import webbrowser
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
    if not app:
        raise ValueError("Debes indicar una aplicacion.")

    maybe_path = Path(app).expanduser()
    system = platform.system()
    if maybe_path.exists():
        if is_python_script_path(maybe_path):
            run_python_file(maybe_path)
            return
        if not is_application_path(maybe_path):
            raise ValueError(f"La ruta no es una aplicacion: {application}")
        open_path(maybe_path)
        return

    if system == "Darwin":
        subprocess.Popen(["open", "-a", app])
        return

    if system == "Windows":
        os.startfile(app)  # type: ignore[attr-defined]
        return

    subprocess.Popen([app])


def is_application_path(path: str | Path) -> bool:
    """Return whether an existing path represents a launchable application."""
    candidate = Path(path).expanduser()
    if not candidate.exists():
        return False
    if is_python_script_path(candidate):
        return True

    system = platform.system()
    if system == "Darwin":
        return candidate.is_dir() and candidate.suffix.lower() == ".app"
    if system == "Windows":
        return candidate.is_file() and candidate.suffix.lower() in {".exe", ".com", ".bat", ".cmd"}
    return candidate.is_file() and os.access(candidate, os.X_OK)


def is_python_script_path(path: str | Path) -> bool:
    candidate = Path(path).expanduser()
    return candidate.is_file() and candidate.suffix.lower() == ".py"


def run_python_file(path: str | Path) -> None:
    """Execute a Python file with the interpreter running this application."""
    script = Path(path).expanduser().resolve()
    if not is_python_script_path(script):
        raise ValueError(f"No es un fichero Python: {path}")
    subprocess.Popen([sys.executable, str(script)], cwd=str(script.parent))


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


def lock_screen() -> None:
    system = platform.system()

    if system == "Darwin":
        command = Path("/System/Library/CoreServices/Menu Extras/User.menu/Contents/Resources/CGSession")
        if command.exists():
            subprocess.Popen([str(command), "-suspend"])
            return
        subprocess.Popen(["pmset", "displaysleepnow"])
        return

    if system == "Windows":
        subprocess.Popen(["rundll32.exe", "user32.dll,LockWorkStation"])
        return

    for command in (
        ["loginctl", "lock-session"],
        ["xdg-screensaver", "lock"],
        ["gnome-screensaver-command", "-l"],
    ):
        try:
            subprocess.Popen(command)
            return
        except FileNotFoundError:
            continue

    raise RuntimeError("No se encontro comando compatible para bloquear pantalla.")


def empty_trash() -> None:
    system = platform.system()

    if system == "Darwin":
        result = subprocess.run(
            ["osascript", "-e", 'tell application "Finder" to empty trash'],
            check=False,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.PIPE,
            text=True,
        )
        if result.returncode != 0:
            raise RuntimeError(result.stderr.strip() or "No se pudo vaciar la papelera.")
        return

    if system == "Windows":
        subprocess.run(
            [
                "powershell",
                "-NoProfile",
                "-Command",
                "Clear-RecycleBin -Force -ErrorAction Stop",
            ],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.PIPE,
            text=True,
        )
        return

    trash_roots = [
        Path.home() / ".local/share/Trash/files",
        Path.home() / ".Trash",
    ]
    removed_any = False
    for trash_root in trash_roots:
        if not trash_root.exists():
            continue
        for child in trash_root.iterdir():
            removed_any = True
            if child.is_dir():
                shutil.rmtree(child)
            else:
                child.unlink()

    if not removed_any:
        return


def open_url(url: str) -> str:
    normalized = _normalize_url(url)
    _open_url_prefer_chrome(normalized)
    return normalized


def search_google(query: str) -> str:
    return _open_search_url("https://www.google.com/search?", {"q": query})


def search_youtube(query: str) -> str:
    return _open_search_url("https://www.youtube.com/results?", {"search_query": query})


def search_github(query: str) -> str:
    return _open_search_url("https://github.com/search?", {"q": query})


def search_stackoverflow(query: str) -> str:
    return _open_search_url("https://stackoverflow.com/search?", {"q": query})


def translate_text(text: str, target_language: str = "es") -> str:
    return _open_search_url(
        "https://translate.google.com/?",
        {"sl": "auto", "tl": target_language, "text": text, "op": "translate"},
    )


def get_clipboard_text() -> str:
    system = platform.system()

    if system == "Darwin":
        return _run_clipboard_command(["pbpaste"])

    if system == "Windows":
        return _run_clipboard_command(["powershell", "-NoProfile", "-Command", "Get-Clipboard -Raw"])

    return _run_first_clipboard_reader(
        [
            ["wl-paste", "-n"],
            ["xclip", "-selection", "clipboard", "-o"],
            ["xsel", "--clipboard", "--output"],
        ]
    )


def set_clipboard_text(value: str) -> None:
    system = platform.system()

    if system == "Darwin":
        _write_clipboard_command(["pbcopy"], value)
        return

    if system == "Windows":
        _write_clipboard_command(["powershell", "-NoProfile", "-Command", "Set-Clipboard"], value)
        return

    _write_first_clipboard_command(
        [
            ["wl-copy"],
            ["xclip", "-selection", "clipboard"],
            ["xsel", "--clipboard", "--input"],
        ],
        value,
    )


def clear_clipboard() -> None:
    set_clipboard_text("")


def copy_path_to_clipboard(path: str | Path) -> Path:
    target = Path(path).expanduser().resolve()
    if not target.exists():
        raise FileNotFoundError(f"No existe la ruta: {target}")
    set_clipboard_text(str(target))
    return target


def _open_search_url(base_url: str, params: dict[str, str]) -> str:
    clean_params = {key: value.strip() for key, value in params.items()}
    if not all(clean_params.values()):
        raise ValueError("La busqueda no puede estar vacia.")

    url = base_url + urlencode(clean_params)
    _open_url_prefer_chrome(url)
    return url


def _normalize_url(value: str) -> str:
    clean = value.strip()
    if not clean:
        raise ValueError("La URL no puede estar vacia.")

    if "://" not in clean:
        clean = "https://" + clean

    parsed = urlparse(clean)
    if parsed.scheme not in {"http", "https"} or not parsed.netloc:
        raise ValueError(f"URL no valida: {value}")
    return clean


def _run_clipboard_command(command: list[str]) -> str:
    result = subprocess.run(command, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
    return result.stdout.rstrip("\n")


def _write_clipboard_command(command: list[str], value: str) -> None:
    subprocess.run(command, input=value, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.PIPE, text=True)


def _run_first_clipboard_reader(commands: list[list[str]]) -> str:
    errors: list[str] = []
    for command in commands:
        try:
            return _run_clipboard_command(command)
        except FileNotFoundError:
            errors.append(command[0])
        except subprocess.CalledProcessError as exc:
            errors.append(exc.stderr.strip() or command[0])
    raise RuntimeError("No se encontro una utilidad de portapapeles compatible: " + ", ".join(errors))


def _write_first_clipboard_command(commands: list[list[str]], value: str) -> None:
    errors: list[str] = []
    for command in commands:
        try:
            _write_clipboard_command(command, value)
            return
        except FileNotFoundError:
            errors.append(command[0])
        except subprocess.CalledProcessError as exc:
            errors.append(exc.stderr.strip() or command[0])
    raise RuntimeError("No se encontro una utilidad de portapapeles compatible: " + ", ".join(errors))


def _open_url_prefer_chrome(url: str) -> None:
    system = platform.system()

    if system == "Darwin":
        chrome = Path("/Applications/Google Chrome.app")
        user_chrome = Path.home() / "Applications" / "Google Chrome.app"
        if chrome.exists() or user_chrome.exists():
            subprocess.Popen(["open", "-a", "Google Chrome", url])
            return
        subprocess.Popen(["open", url])
        return

    if system == "Windows":
        chrome_paths = [
            Path(os.environ.get("PROGRAMFILES", "")) / "Google" / "Chrome" / "Application" / "chrome.exe",
            Path(os.environ.get("PROGRAMFILES(X86)", "")) / "Google" / "Chrome" / "Application" / "chrome.exe",
            Path(os.environ.get("LOCALAPPDATA", "")) / "Google" / "Chrome" / "Application" / "chrome.exe",
        ]
        for chrome_path in chrome_paths:
            if chrome_path.exists():
                subprocess.Popen([str(chrome_path), url])
                return
        webbrowser.open(url)
        return

    for command in ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser"):
        try:
            subprocess.Popen([command, url])
            return
        except FileNotFoundError:
            continue
    webbrowser.open(url)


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
