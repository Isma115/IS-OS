#!/usr/bin/env python3
"""
Buscador de registros en Excel por columnas poligono y parcela.

Uso:
    python3 buscar_excel_poligono_parcela.py
"""

from __future__ import annotations

import re
import unicodedata
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

try:
    import pandas as pd
except ImportError as exc:  # pragma: no cover
    raise SystemExit(
        "Falta la libreria pandas. Instala dependencias con:\n"
        "python3 -m pip install pandas openpyxl"
    ) from exc


def normalize_column_name(name: str) -> str:
    text = unicodedata.normalize("NFKD", str(name))
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    return text.strip().lower().replace(" ", "").replace("_", "")


def normalize_cell_value(value: object) -> str:
    if value is None:
        return ""

    text = str(value).strip()
    if not text or text.lower() == "nan":
        return ""

    compact = text.replace(",", ".")
    if re.fullmatch(r"[+-]?\d+(?:\.0+)?", compact):
        try:
            return str(int(float(compact)))
        except (TypeError, ValueError):
            pass

    return text.upper()


def is_numeric_like(text: str) -> bool:
    compact = text.strip().replace(",", ".")
    return bool(re.fullmatch(r"[+-]?\d+(?:\.\d+)?", compact))


class ExcelSearchApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Buscador Excel por Poligono, Parcela y Sector")
        self.geometry("1200x700")

        self.dataframe: pd.DataFrame | None = None
        self.poligono_column: str | None = None
        self.parcela_column: str | None = None
        self.sector_column: str | None = None
        self.column_widths: dict[str, int] = {}
        self.selected_cell: tuple[str, str] | None = None

        self._build_ui()

    def _build_ui(self) -> None:
        top_frame = ttk.Frame(self, padding=10)
        top_frame.pack(fill="x")

        ttk.Button(top_frame, text="Cargar Excel", command=self.load_excel).grid(
            row=0, column=0, padx=(0, 10), pady=5, sticky="w"
        )

        self.file_label = ttk.Label(top_frame, text="Ningun archivo cargado")
        self.file_label.grid(row=0, column=1, columnspan=6, pady=5, sticky="w")

        ttk.Label(top_frame, text="Poligono").grid(row=1, column=0, padx=(0, 6), pady=5, sticky="w")
        self.poligono_entry = ttk.Entry(top_frame, width=20)
        self.poligono_entry.grid(row=1, column=1, padx=(0, 10), pady=5, sticky="w")

        ttk.Label(top_frame, text="Parcela").grid(row=1, column=2, padx=(0, 6), pady=5, sticky="w")
        self.parcela_entry = ttk.Entry(top_frame, width=20)
        self.parcela_entry.grid(row=1, column=3, padx=(0, 10), pady=5, sticky="w")

        ttk.Label(top_frame, text="Sector").grid(row=1, column=4, padx=(0, 6), pady=5, sticky="w")
        self.sector_entry = ttk.Entry(top_frame, width=20)
        self.sector_entry.grid(row=1, column=5, padx=(0, 10), pady=5, sticky="w")

        ttk.Button(top_frame, text="Buscar", command=self.search).grid(row=1, column=6, padx=(0, 8), pady=5)
        ttk.Button(top_frame, text="Limpiar filtros", command=self.clear_filters).grid(row=1, column=7, pady=5)

        self.status_label = ttk.Label(top_frame, text="Sin resultados")
        self.status_label.grid(row=2, column=0, columnspan=8, pady=(4, 0), sticky="w")

        table_frame = ttk.Frame(self, padding=(10, 0, 10, 10))
        table_frame.pack(fill="both", expand=True)

        self.tree = ttk.Treeview(table_frame, show="headings")
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.tree.bind("<Button-1>", self._select_cell, add="+")
        self.tree.bind("<ButtonRelease-1>", self._capture_column_widths, add="+")
        self.tree.bind("<Double-1>", self._copy_cell_from_event, add="+")
        self.tree.bind("<Control-c>", self.copy_selected_cell, add="+")
        self.tree.bind("<Button-3>", self._open_context_menu, add="+")
        self.tree.bind("<Control-Button-1>", self._open_context_menu, add="+")

        v_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        h_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")

        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        self.context_menu = tk.Menu(self, tearoff=0)
        self.context_menu.add_command(label="Copiar celda", command=self.copy_selected_cell)

    def load_excel(self) -> None:
        path_str = filedialog.askopenfilename(
            title="Seleccionar Excel",
            filetypes=[("Excel", "*.xlsx *.xls *.xlsm"), ("Todos los archivos", "*.*")],
        )
        if not path_str:
            return

        path = Path(path_str)
        try:
            dataframe = pd.read_excel(path, dtype=str)
        except Exception as exc:
            messagebox.showerror("Error", f"No se pudo leer el archivo:\n{exc}")
            return

        dataframe = dataframe.fillna("")
        poligono_column = self._find_column(
            dataframe=dataframe,
            candidates={"poligono"},
            prefer_numeric=True,
        )
        parcela_column = self._find_column(
            dataframe=dataframe,
            candidates={"parcela"},
            prefer_numeric=True,
        )
        sector_column = self._find_column(
            dataframe=dataframe,
            candidates={"sector"},
            prefer_numeric=True,
        )
        if poligono_column is None or parcela_column is None or sector_column is None:
            messagebox.showerror(
                "Columnas no encontradas",
                "No se encontraron las columnas obligatorias 'poligono', 'parcela' y 'sector'.",
            )
            return

        self.dataframe = dataframe
        self.poligono_column = poligono_column
        self.parcela_column = parcela_column
        self.sector_column = sector_column
        self.file_label.configure(text=str(path))
        self._show_dataframe(self.dataframe)
        self.status_label.configure(
            text=(
                f"Archivo cargado: {len(self.dataframe)} registros. "
                f"Columnas usadas: {self.poligono_column}, {self.parcela_column}, {self.sector_column}"
            )
        )

    def _find_column(
        self,
        dataframe: pd.DataFrame,
        candidates: set[str],
        prefer_numeric: bool = False,
    ) -> str | None:
        normalized_candidates = {normalize_column_name(value) for value in candidates}
        matches = [
            str(column)
            for column in dataframe.columns
            if normalize_column_name(column) in normalized_candidates
        ]
        if not matches:
            return None
        if len(matches) == 1:
            return matches[0]

        # Si hay columnas ambiguas (ej. PARCELA y parcela), priorizamos:
        # 1) nombre exacto en minusculas
        # 2) columna con mayor porcentaje de valores numericos
        exact_lower = []
        for col in matches:
            if str(col).strip().lower() in normalized_candidates:
                exact_lower.append(col)
        candidates_to_score = exact_lower or matches

        if prefer_numeric:
            best_column = None
            best_ratio = -1.0
            for col in candidates_to_score:
                series = dataframe[col].fillna("").astype(str)
                non_empty = series[series.str.strip() != ""]
                if len(non_empty) == 0:
                    ratio = 0.0
                else:
                    numeric_count = non_empty.map(is_numeric_like).sum()
                    ratio = float(numeric_count) / float(len(non_empty))
                if ratio > best_ratio:
                    best_ratio = ratio
                    best_column = col
            if best_column is not None:
                return best_column

        return candidates_to_score[0]

    def _show_dataframe(self, dataframe: pd.DataFrame) -> None:
        self._capture_column_widths()
        self.tree.delete(*self.tree.get_children())
        columns = [str(col) for col in dataframe.columns]
        self.tree["columns"] = columns

        for col in columns:
            self.tree.heading(col, text=col)
            width = self.column_widths.get(col, 140)
            self.tree.column(col, width=width, anchor="w", minwidth=80, stretch=True)

        for row in dataframe.itertuples(index=False, name=None):
            values = ["" if value is None else str(value) for value in row]
            self.tree.insert("", "end", values=values)

    def _capture_column_widths(self, _event: object = None) -> None:
        columns = list(self.tree["columns"])
        for col in columns:
            try:
                width = int(self.tree.column(col, "width"))
            except (TypeError, ValueError, tk.TclError):
                continue
            if width > 0:
                self.column_widths[str(col)] = width

    def _cell_from_event(self, event: tk.Event) -> tuple[str, str] | None:
        if self.tree.identify("region", event.x, event.y) != "cell":
            return None
        row_id = self.tree.identify_row(event.y)
        column_id = self.tree.identify_column(event.x)
        if not row_id or not column_id:
            return None
        return row_id, column_id

    def _select_cell(self, event: tk.Event) -> None:
        cell = self._cell_from_event(event)
        if cell is None:
            return
        row_id, column_id = cell
        self.selected_cell = (row_id, column_id)
        self.tree.selection_set(row_id)
        self.tree.focus(row_id)

    def _cell_value(self, row_id: str, column_id: str) -> str:
        values = self.tree.item(row_id, "values")
        try:
            index = int(column_id[1:]) - 1
        except (TypeError, ValueError):
            return ""
        if index < 0 or index >= len(values):
            return ""
        return str(values[index])

    def copy_selected_cell(self, _event: object = None) -> str | None:
        if self.selected_cell is None:
            return None

        row_id, column_id = self.selected_cell
        value = self._cell_value(row_id, column_id)
        self.clipboard_clear()
        self.clipboard_append(value)
        self.update_idletasks()
        self.status_label.configure(text="Celda copiada al portapapeles")
        return "break"

    def _copy_cell_from_event(self, event: tk.Event) -> str:
        cell = self._cell_from_event(event)
        if cell is None:
            return "break"
        self.selected_cell = cell
        self.tree.selection_set(cell[0])
        self.tree.focus(cell[0])
        self.copy_selected_cell()
        return "break"

    def _open_context_menu(self, event: tk.Event) -> str:
        cell = self._cell_from_event(event)
        if cell is None:
            return "break"
        self.selected_cell = cell
        self.tree.selection_set(cell[0])
        self.tree.focus(cell[0])
        self.context_menu.tk_popup(event.x_root, event.y_root)
        return "break"

    def search(self) -> None:
        if (
            self.dataframe is None
            or self.poligono_column is None
            or self.parcela_column is None
            or self.sector_column is None
        ):
            messagebox.showwarning("Aviso", "Primero carga un archivo Excel.")
            return

        poligono_filter = normalize_cell_value(self.poligono_entry.get())
        parcela_filter = normalize_cell_value(self.parcela_entry.get())
        sector_filter = normalize_cell_value(self.sector_entry.get())

        filtered = self.dataframe.copy()
        if poligono_filter:
            mask_pol = filtered[self.poligono_column].map(normalize_cell_value) == poligono_filter
            filtered = filtered[mask_pol]

        if parcela_filter:
            mask_par = filtered[self.parcela_column].map(normalize_cell_value) == parcela_filter
            filtered = filtered[mask_par]

        if sector_filter:
            mask_sec = filtered[self.sector_column].map(normalize_cell_value) == sector_filter
            filtered = filtered[mask_sec]

        self._show_dataframe(filtered)
        self.status_label.configure(text=f"Resultados: {len(filtered)} registros")

    def clear_filters(self) -> None:
        self.poligono_entry.delete(0, "end")
        self.parcela_entry.delete(0, "end")
        self.sector_entry.delete(0, "end")
        if self.dataframe is not None:
            self._show_dataframe(self.dataframe)
            self.status_label.configure(text=f"Resultados: {len(self.dataframe)} registros")
        else:
            self.status_label.configure(text="Sin resultados")


def main() -> None:
    app = ExcelSearchApp()
    app.mainloop()


if __name__ == "__main__":
    main()
