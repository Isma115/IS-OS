from __future__ import annotations

from dataclasses import dataclass
import atexit
import os
from pathlib import Path
import shutil
import subprocess
import sys
import threading


@dataclass(frozen=True)
class DirectoryEntry:
    path: str
    name: str
    relative_path: str
    kind: str


class SearchService:
    def __init__(self, app_root: Path | None = None, worker_path: Path | None = None) -> None:
        self.app_root = app_root or Path(__file__).resolve().parent.parent
        self.worker_path = worker_path
        self._process: subprocess.Popen[str] | None = None
        self._lock = threading.Lock()
        self._disabled = False

    def addon_dirs(self, addons_dir: Path) -> list[Path]:
        records = self._request(["addon_dirs", str(addons_dir)])
        if records is None:
            return _python_addon_dirs(addons_dir)
        return [Path(fields[0]) for record, fields in records if record == "PATH" and fields]

    def scan_directory(
        self,
        root: Path,
        max_depth: int,
        max_entries: int,
        include_hidden: bool = False,
    ) -> list[DirectoryEntry]:
        records = self._request(
            [
                "scan",
                str(root),
                str(max(0, max_depth)),
                str(max(0, max_entries)),
                "1" if include_hidden else "0",
            ]
        )
        if records is None:
            return _python_scan_directory(root, max_depth, max_entries, include_hidden)

        entries: list[DirectoryEntry] = []
        for record, fields in records:
            if record != "ENTRY" or len(fields) != 4:
                continue
            kind, name, relative_path, path = fields
            entries.append(DirectoryEntry(path=path, name=name, relative_path=relative_path, kind=kind))
        return entries

    def applications(self, roots: list[Path]) -> list[Path]:
        records = self._request(["apps", *(str(root) for root in roots)])
        if records is None:
            return _python_applications(roots)
        return [Path(fields[0]) for record, fields in records if record == "APP" and fields]

    def close(self) -> None:
        process = self._process
        self._process = None
        if process is None:
            return
        stdin = process.stdin
        stdout = process.stdout
        try:
            if stdin is not None:
                stdin.write("quit\n")
                stdin.flush()
        except OSError:
            pass

        try:
            process.wait(timeout=1)
        except subprocess.TimeoutExpired:
            try:
                process.terminate()
                process.wait(timeout=1)
            except OSError:
                pass
            except subprocess.TimeoutExpired:
                pass

        for pipe in (stdin, stdout):
            try:
                if pipe is not None:
                    pipe.close()
            except OSError:
                pass

    def _request(self, fields: list[str]) -> list[tuple[str, list[str]]] | None:
        process = self._ensure_process()
        if process is None or process.stdin is None or process.stdout is None:
            return None

        line = "\t".join(_encode_field(field) for field in fields)
        with self._lock:
            try:
                process.stdin.write(line + "\n")
                process.stdin.flush()
            except OSError:
                self._disable_worker()
                return None

            records: list[tuple[str, list[str]]] = []
            has_error = False
            while True:
                response = process.stdout.readline()
                if not response:
                    self._disable_worker()
                    return None

                response = response.rstrip("\n")
                if response == "END":
                    return None if has_error else records

                parts = response.split("\t")
                record = parts[0]
                values = [_decode_field(value) for value in parts[1:]]
                if record == "ERR":
                    has_error = True
                    continue
                records.append((record, values))

    def _ensure_process(self) -> subprocess.Popen[str] | None:
        if self._disabled:
            return None
        if self._process is not None and self._process.poll() is None:
            return self._process

        worker = self._resolve_worker_path()
        if worker is None:
            self._disabled = True
            return None

        try:
            self._process = subprocess.Popen(
                [str(worker)],
                stdin=subprocess.PIPE,
                stdout=subprocess.PIPE,
                stderr=subprocess.DEVNULL,
                text=True,
                encoding="utf-8",
                bufsize=1,
            )
        except OSError:
            self._disabled = True
            return None
        return self._process

    def _resolve_worker_path(self) -> Path | None:
        if self.worker_path is not None:
            return self.worker_path if self.worker_path.exists() else None

        configured = os.environ.get("IS_OS_SEARCH_WORKER")
        if configured:
            worker = Path(configured).expanduser()
            return worker if worker.exists() else None

        manifest = self.app_root / "search_worker" / "Cargo.toml"
        binary = _default_binary_path(self.app_root)
        if binary.exists() and not _sources_newer_than(binary, manifest.parent):
            return binary

        cargo = shutil.which("cargo")
        if cargo is None or not manifest.exists():
            return binary if binary.exists() else None

        try:
            result = subprocess.run(
                [cargo, "build", "--manifest-path", str(manifest), "--release"],
                cwd=self.app_root,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.PIPE,
                text=True,
                timeout=90,
            )
        except (OSError, subprocess.TimeoutExpired):
            return binary if binary.exists() else None

        if result.returncode != 0:
            return binary if binary.exists() else None
        return binary if binary.exists() else None

    def _disable_worker(self) -> None:
        self.close()
        self._disabled = True


_default_service: SearchService | None = None


def get_search_service() -> SearchService:
    global _default_service
    if _default_service is None:
        _default_service = SearchService()
        atexit.register(_default_service.close)
    return _default_service


def _default_binary_path(app_root: Path) -> Path:
    suffix = ".exe" if sys.platform.startswith("win") else ""
    return app_root / "search_worker" / "target" / "release" / f"is_os_search_worker{suffix}"


def _sources_newer_than(binary: Path, source_root: Path) -> bool:
    try:
        binary_mtime = binary.stat().st_mtime
    except OSError:
        return True

    for source in source_root.rglob("*"):
        if "target" in source.parts:
            continue
        if not source.is_file():
            continue
        try:
            if source.stat().st_mtime > binary_mtime:
                return True
        except OSError:
            continue
    return False


def _python_addon_dirs(addons_dir: Path) -> list[Path]:
    try:
        return sorted(path for path in addons_dir.iterdir() if path.is_dir())
    except OSError:
        return []


def _python_scan_directory(root: Path, max_depth: int, max_entries: int, include_hidden: bool) -> list[DirectoryEntry]:
    pending: list[tuple[Path, int]] = [(root, 0)]
    scanned = 0
    entries: list[DirectoryEntry] = []
    while pending and scanned < max_entries:
        directory, depth = pending.pop(0)
        try:
            children = sorted(directory.iterdir(), key=lambda item: (not item.is_dir(), item.name.lower()))
        except OSError:
            continue

        for child in children:
            if scanned >= max_entries:
                break
            if child.name.startswith(".") and not include_hidden:
                continue

            scanned += 1
            entries.append(
                DirectoryEntry(
                    path=str(child),
                    name=child.name,
                    relative_path=_relative_path_label(child, root),
                    kind=_path_kind(child),
                )
            )

            if depth + 1 < max_depth and child.is_dir():
                pending.append((child, depth + 1))
    return entries


def _python_applications(roots: list[Path]) -> list[Path]:
    applications: list[Path] = []
    seen: set[str] = set()
    for root in roots:
        for path in _iter_apps(root, depth=0, scanned=[0]):
            real_path = str(path)
            if real_path in seen:
                continue
            seen.add(real_path)
            applications.append(path)
    return applications


def _iter_apps(root: Path, depth: int, scanned: list[int]):
    if depth > 10 or scanned[0] >= 100_000:
        return
    try:
        children = sorted(root.iterdir(), key=lambda item: (not item.is_dir(), item.name.lower()))
    except OSError:
        return
    for child in children:
        if scanned[0] >= 100_000:
            return
        if not child.is_dir():
            continue
        scanned[0] += 1
        if child.suffix == ".app":
            yield child
            continue
        yield from _iter_apps(child, depth + 1, scanned)


def _path_kind(path: Path) -> str:
    if path.is_file():
        return "file"
    if path.is_dir():
        return "directory"
    return "path"


def _relative_path_label(path: Path, root: Path) -> str:
    try:
        return str(path.relative_to(root))
    except ValueError:
        return path.name


def _encode_field(value: str) -> str:
    return (
        value.replace("%", "%25")
        .replace("\t", "%09")
        .replace("\n", "%0A")
        .replace("\r", "%0D")
    )


def _decode_field(value: str) -> str:
    decoded: list[str] = []
    index = 0
    while index < len(value):
        if value[index] == "%" and index + 2 < len(value):
            code = value[index + 1 : index + 3]
            if code == "25":
                decoded.append("%")
                index += 3
                continue
            if code == "09":
                decoded.append("\t")
                index += 3
                continue
            if code == "0A":
                decoded.append("\n")
                index += 3
                continue
            if code == "0D":
                decoded.append("\r")
                index += 3
                continue
        decoded.append(value[index])
        index += 1
    return "".join(decoded)
