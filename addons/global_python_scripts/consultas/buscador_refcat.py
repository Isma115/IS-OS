#!/usr/bin/env python3
"""Busca referencias catastrales en SHP de forma recursiva."""

from __future__ import annotations

import queue
import threading
import tkinter as tk
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Iterable

try:
    import shapefile
except ImportError:  # pragma: no cover - se informa al abrir la ventana.
    shapefile = None


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_SHP_ROOT = BASE_DIR / "base de SHP"
SUPPORTED_ENCODINGS = ("utf-8", "latin1", "cp1252")
REFCAT_FIELD_HINTS = (
    "REFCAT",
    "REFCATAS",
    "REFCATASTR",
    "REF_CATAST",
    "REFERENCIA",
    "REF",
    "RC",
)
MAX_ATTR_TEXT = 1200


@dataclass(frozen=True)
class SearchResult:
    target_refcat: str
    shp_path: Path
    record_number: int
    field_name: str
    field_value: Any
    encoding: str
    attributes: dict[str, Any]


def normalize_refcat(value: Any) -> str:
    """Normaliza refcats para comparar valores escritos con espacios."""
    if value is None:
        return ""
    return "".join(str(value).strip().upper().split())


def parse_refcats(text: str) -> list[str]:
    refcats: list[str] = []
    seen: set[str] = set()
    for part in text.split(","):
        refcat = normalize_refcat(part)
        if not refcat or refcat in seen:
            continue
        refcats.append(refcat)
        seen.add(refcat)
    return refcats


def iter_shapefiles(root: Path) -> list[Path]:
    if root.is_file() and root.suffix.lower() == ".shp":
        return [root]
    if not root.exists():
        raise FileNotFoundError(f"No existe la carpeta base: {root}")
    if not root.is_dir():
        raise ValueError(f"La ruta base no es una carpeta ni un SHP: {root}")

    return sorted(path for path in root.rglob("*") if path.suffix.lower() == ".shp")


def field_names(reader: "shapefile.Reader") -> list[str]:
    return [field[0] for field in reader.fields[1:]]


def ordered_field_indexes(names: list[str]) -> list[int]:
    normalized_names = [name.strip().upper() for name in names]
    refcat_like = [
        index
        for index, name in enumerate(normalized_names)
        if name in REFCAT_FIELD_HINTS or "REFCAT" in name or "CATAST" in name
    ]
    rest = [index for index in range(len(names)) if index not in refcat_like]
    return refcat_like + rest


def clean_value(value: Any) -> str:
    if value is None:
        return ""
    return " ".join(str(value).strip().split())


def attributes_text(attributes: dict[str, Any]) -> str:
    parts = [
        f"{name}={clean_value(value)}"
        for name, value in attributes.items()
        if clean_value(value)
    ]
    text = " | ".join(parts)
    if len(text) > MAX_ATTR_TEXT:
        return text[: MAX_ATTR_TEXT - 3] + "..."
    return text


def shp_parent_context(shp_path: Path) -> str:
    """Devuelve bisabuelo/abuelo/padre del SHP, sin incluir el archivo."""
    parent_parts = shp_path.parent.parts[-3:]
    return "/".join(parent_parts)


def search_in_shp(shp_path: Path, target_refcats: set[str]) -> tuple[list[SearchResult], str | None]:
    last_error: str | None = None

    for encoding in SUPPORTED_ENCODINGS:
        matches: list[SearchResult] = []
        try:
            with shapefile.Reader(str(shp_path), encoding=encoding) as reader:
                names = field_names(reader)
                indexes = ordered_field_indexes(names)

                for record_number, record in enumerate(reader.iterRecords(), start=1):
                    values = list(record)
                    matched_index = None
                    matched_refcat = None
                    for index in indexes:
                        if index >= len(values):
                            continue
                        current_refcat = normalize_refcat(values[index])
                        if current_refcat in target_refcats:
                            matched_index = index
                            matched_refcat = current_refcat
                            break

                    if matched_index is None or matched_refcat is None:
                        continue

                    attributes = dict(zip(names, values))
                    matches.append(
                        SearchResult(
                            target_refcat=matched_refcat,
                            shp_path=shp_path,
                            record_number=record_number,
                            field_name=names[matched_index],
                            field_value=values[matched_index],
                            encoding=encoding,
                            attributes=attributes,
                        )
                    )
            return matches, None
        except UnicodeDecodeError as exc:
            last_error = f"Error de codificacion con {encoding}: {exc}"
        except Exception as exc:  # Un SHP corrupto no debe detener toda la busqueda.
            return [], f"{type(exc).__name__}: {exc}"

    return [], last_error


def search_refcat(root: Path, refcat: str) -> tuple[list[SearchResult], list[str], int]:
    if shapefile is None:
        raise RuntimeError("Falta la libreria pyshp. Instalala con: python3 -m pip install pyshp")

    target_refcats = set(parse_refcats(refcat))
    if not target_refcats:
        raise ValueError("Introduce una o varias referencias catastrales separadas por comas.")

    shp_files = iter_shapefiles(root)
    errors: list[str] = []
    results: list[SearchResult] = []

    for shp_path in shp_files:
        matches, error = search_in_shp(shp_path, target_refcats)
        results.extend(matches)
        if error:
            errors.append(f"{shp_path}: {error}")

    return results, errors, len(shp_files)


class RefcatSearchApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Buscador REFCAT en SHP")
        self.geometry("1180x680")
        self.minsize(900, 520)

        DEFAULT_SHP_ROOT.mkdir(parents=True, exist_ok=True)

        self.events: queue.Queue[tuple[str, Any]] = queue.Queue()
        self.search_thread: threading.Thread | None = None

        self.folder_var = tk.StringVar(value=str(DEFAULT_SHP_ROOT))
        self.status_var = tk.StringVar(value="Preparado.")
        self.summary_var = tk.StringVar(value="0 resultados")

        self._build_ui()
        self.after(100, self._process_events)

    def _build_ui(self) -> None:
        outer = ttk.Frame(self, padding=12)
        outer.pack(fill=tk.BOTH, expand=True)

        form = ttk.Frame(outer)
        form.pack(fill=tk.X)
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="REFCAT").grid(row=0, column=0, sticky=tk.NW, padx=(0, 8), pady=4)
        self.refcat_text = tk.Text(
            form,
            height=4,
            width=70,
            wrap=tk.WORD,
            undo=True,
        )
        self.refcat_text.grid(row=0, column=1, sticky=tk.EW, pady=4)
        self.refcat_text.bind("<Control-Return>", lambda _event: self.start_search())
        self.refcat_text.bind("<Command-Return>", lambda _event: self.start_search())

        self.search_button = ttk.Button(form, text="Buscar", command=self.start_search)
        self.search_button.grid(row=0, column=2, sticky=tk.NSEW, padx=(8, 0), pady=4)

        ttk.Label(form, text="Carpeta base").grid(row=1, column=0, sticky=tk.W, padx=(0, 8), pady=4)
        ttk.Entry(form, textvariable=self.folder_var).grid(row=1, column=1, sticky=tk.EW, pady=4)
        ttk.Button(form, text="Seleccionar...", command=self.choose_folder).grid(
            row=1, column=2, sticky=tk.E, padx=(8, 0), pady=4
        )

        info = ttk.Frame(outer)
        info.pack(fill=tk.X, pady=(8, 6))
        ttk.Label(info, textvariable=self.summary_var).pack(side=tk.LEFT)
        ttk.Label(info, textvariable=self.status_var).pack(side=tk.RIGHT)

        table_frame = ttk.Frame(outer)
        table_frame.pack(fill=tk.BOTH, expand=True)

        columns = ("target", "shp", "record", "field", "value", "encoding", "attributes")
        self.table = ttk.Treeview(table_frame, columns=columns, show="headings")
        self.table.heading("target", text="REFCAT buscado")
        self.table.heading("shp", text="Ruta SHP")
        self.table.heading("record", text="Registro")
        self.table.heading("field", text="Campo")
        self.table.heading("value", text="Valor")
        self.table.heading("encoding", text="Codificacion")
        self.table.heading("attributes", text="Atributos del registro")

        self.table.column("target", width=150, minwidth=120)
        self.table.column("shp", width=310, minwidth=180)
        self.table.column("record", width=75, minwidth=60, anchor=tk.E)
        self.table.column("field", width=110, minwidth=80)
        self.table.column("value", width=150, minwidth=110)
        self.table.column("encoding", width=95, minwidth=80)
        self.table.column("attributes", width=420, minwidth=180)

        yscroll = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.table.yview)
        xscroll = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self.table.xview)
        self.table.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)

        self.table.grid(row=0, column=0, sticky=tk.NSEW)
        yscroll.grid(row=0, column=1, sticky=tk.NS)
        xscroll.grid(row=1, column=0, sticky=tk.EW)
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)

        self.refcat_text.focus_set()

    def choose_folder(self) -> None:
        selected = filedialog.askdirectory(
            title="Selecciona la carpeta base de SHP",
            initialdir=self.folder_var.get() or str(DEFAULT_SHP_ROOT),
        )
        if selected:
            self.folder_var.set(selected)

    def start_search(self) -> None:
        if self.search_thread and self.search_thread.is_alive():
            messagebox.showinfo("Busqueda en curso", "Espera a que termine la busqueda actual.")
            return

        refcat = self.refcat_text.get("1.0", tk.END)
        folder = Path(self.folder_var.get()).expanduser()

        for item in self.table.get_children():
            self.table.delete(item)
        self.summary_var.set("Buscando...")
        self.status_var.set("Revisando SHP de forma recursiva...")
        self.search_button.configure(state=tk.DISABLED)

        self.search_thread = threading.Thread(
            target=self._search_worker,
            args=(folder, refcat),
            daemon=True,
        )
        self.search_thread.start()

    def _search_worker(self, folder: Path, refcat: str) -> None:
        try:
            results, errors, shp_count = search_refcat(folder, refcat)
            self.events.put(("results", (results, errors, shp_count)))
        except Exception as exc:
            self.events.put(("error", f"{type(exc).__name__}: {exc}"))

    def _process_events(self) -> None:
        try:
            while True:
                event, payload = self.events.get_nowait()
                if event == "results":
                    self._show_results(*payload)
                elif event == "error":
                    self._show_error(payload)
        except queue.Empty:
            pass
        finally:
            self.after(100, self._process_events)

    def _show_results(
        self,
        results: Iterable[SearchResult],
        errors: list[str],
        shp_count: int,
    ) -> None:
        results = list(results)
        for result in results:
            self.table.insert(
                "",
                tk.END,
                values=(
                    result.target_refcat,
                    shp_parent_context(result.shp_path),
                    result.record_number,
                    result.field_name,
                    clean_value(result.field_value),
                    result.encoding,
                    attributes_text(result.attributes),
                ),
            )

        self.summary_var.set(f"{len(results)} resultado(s) en {shp_count} SHP revisado(s)")
        if errors:
            self.status_var.set(f"{len(errors)} SHP no se pudieron leer. Revisa la consola.")
            print("SHP con errores:")
            for error in errors:
                print(f"- {error}")
        else:
            self.status_var.set("Busqueda terminada.")
        self.search_button.configure(state=tk.NORMAL)

    def _show_error(self, error: str) -> None:
        self.summary_var.set("0 resultados")
        self.status_var.set("Error.")
        self.search_button.configure(state=tk.NORMAL)
        messagebox.showerror("Error", error)


def main() -> None:
    app = RefcatSearchApp()
    app.mainloop()


if __name__ == "__main__":
    main()
