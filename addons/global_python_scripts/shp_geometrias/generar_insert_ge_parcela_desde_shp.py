#!/usr/bin/env python3
"""Genera un INSERT de ge_parcelas a partir de PARCELA.SHP y un refcat."""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import shapefile
from pyproj import CRS, Transformer
from shapely.geometry import MultiPolygon, Polygon
from shapely.geometry import shape as shapely_shape
from shapely.ops import transform as shapely_transform
from shapely.wkt import dumps as wkt_dumps


DEFAULT_DATABASE = "hidrasmart_is_b1"
DEFAULT_TABLE = "ge_parcelas"
DEFAULT_TERMINO_MUNICIPAL = "ARGAMASILLA DE ALBA"
DEFAULT_ENCODING = "latin1"
IDENTIFIER_RE = re.compile(r"^[A-Za-z0-9_]+$")


@dataclass(frozen=True)
class ParcelRecord:
    refcat: str
    dimension: Any
    fecha_alta: Any
    fecha_baja: Any
    poligono: Any
    parcela: Any
    geometry_wkt: str


def project_root() -> Path:
    return Path(__file__).resolve().parents[3]


def default_shp_path() -> Path:
    return project_root() / "ficheros" / "Parcelas_Argamasilla" / "PARCELA.SHP"


def normalize_refcat(value: Any) -> str:
    return str(value or "").strip().upper()


def clean_text(value: Any) -> str:
    return " ".join(str(value or "").strip().split())


def validate_identifier(value: str, label: str) -> str:
    if not IDENTIFIER_RE.fullmatch(value):
        raise ValueError(f"{label} invalido para SQL: {value!r}")
    return value


def sql_string(value: Any) -> str:
    return "'" + str(value).replace("\\", "\\\\").replace("'", "''") + "'"


def sql_nullable_string(value: Any) -> str:
    text = clean_text(value)
    return sql_string(text) if text else "NULL"


def sql_number(value: Any) -> str:
    if value in (None, ""):
        return "NULL"

    text = str(value).strip().replace(",", ".")
    if not text:
        return "NULL"

    try:
        number = float(text)
    except ValueError:
        return "NULL"

    return str(int(number)) if number.is_integer() else str(number)


def sql_date(value: Any) -> str:
    text = str(value or "").strip()
    if not text or text in {"0", "99999999"}:
        return "NULL"

    if len(text) == 8 and text.isdigit():
        return sql_string(f"{text[0:4]}-{text[4:6]}-{text[6:8]}")

    return sql_string(text)


def sql_geometry(wkt: str) -> str:
    return f"ST_GeomFromText({sql_string(wkt)}, 4326)"


def shape_transformer(shp_path: Path) -> Any:
    prj_path = shp_path.with_suffix(".PRJ")
    if not prj_path.exists():
        prj_path = shp_path.with_suffix(".prj")
    if not prj_path.exists():
        raise FileNotFoundError(f"No existe el archivo de proyeccion para el SHP: {prj_path}")

    source_crs = CRS.from_wkt(prj_path.read_text(encoding="utf-8"))
    return Transformer.from_crs(source_crs, CRS.from_epsg(4326), always_xy=True).transform


def force_multipolygon(geometry: Any) -> MultiPolygon:
    if geometry is None or geometry.is_empty:
        raise ValueError("La geometria del registro esta vacia")

    if isinstance(geometry, MultiPolygon):
        return geometry

    if isinstance(geometry, Polygon):
        return MultiPolygon([geometry])

    polygons = [part for part in getattr(geometry, "geoms", []) if isinstance(part, Polygon)]
    if polygons:
        return MultiPolygon(polygons)

    raise ValueError(f"La geometria no es poligonal: {geometry.geom_type}")


def shape_to_multipolygon_wkt(shape_object: Any, transformer: Any) -> str:
    geometry = shapely_shape(shape_object.__geo_interface__)
    geometry_4326 = shapely_transform(transformer, geometry)
    multipolygon = force_multipolygon(geometry_4326)
    return wkt_dumps(multipolygon, rounding_precision=15, trim=True)


def read_parcel_by_refcat(shp_path: Path, refcat: str, encoding: str) -> ParcelRecord:
    if not shp_path.exists():
        raise FileNotFoundError(f"No existe el SHP: {shp_path}")

    target_refcat = normalize_refcat(refcat)
    if not target_refcat:
        raise ValueError("El refcat no puede estar vacio")

    transformer = shape_transformer(shp_path)
    matches: list[ParcelRecord] = []

    with shapefile.Reader(str(shp_path), encoding=encoding) as reader:
        fields = [field.name for field in reader.fields[1:]]
        required_fields = {"REFCAT", "AREA", "FECHAALTA", "FECHABAJA", "MASA", "PARCELA"}
        missing_fields = sorted(required_fields - set(fields))
        if missing_fields:
            raise ValueError(f"Faltan campos en el SHP: {', '.join(missing_fields)}")

        for shape_record in reader.iterShapeRecords():
            row = dict(zip(fields, shape_record.record))
            current_refcat = normalize_refcat(row.get("REFCAT"))
            if current_refcat != target_refcat:
                continue

            matches.append(
                ParcelRecord(
                    refcat=current_refcat,
                    dimension=row.get("AREA"),
                    fecha_alta=row.get("FECHAALTA"),
                    fecha_baja=row.get("FECHABAJA"),
                    poligono=row.get("MASA"),
                    parcela=row.get("PARCELA"),
                    geometry_wkt=shape_to_multipolygon_wkt(shape_record.shape, transformer),
                )
            )

    if not matches:
        raise LookupError(f"No se encontro ningun registro exacto para REFCAT={target_refcat}")

    if len(matches) > 1:
        raise LookupError(f"Se encontraron {len(matches)} registros para REFCAT={target_refcat}")

    return matches[0]


def build_insert_sql(
    parcel: ParcelRecord,
    database: str,
    table: str,
    id_parcela: str | None,
    provisional: int,
    id_propietario: int | None,
    paraje: str | None,
    sector: str | None,
    termino_municipal: str | None,
) -> str:
    database = validate_identifier(database, "Base de datos")
    table = validate_identifier(table, "Tabla")

    columns = [
        "idParcela",
        "refCat",
        "dimension",
        "provisional",
        "fechaAlta",
        "fechaBaja",
        "idPropietario",
        "geometrygood",
        "poligono",
        "parcela",
        "paraje",
        "sector",
        "terminoMunicipal",
    ]
    values = [
        sql_string(id_parcela or parcel.refcat),
        sql_string(parcel.refcat),
        sql_number(parcel.dimension),
        sql_number(provisional),
        sql_date(parcel.fecha_alta),
        sql_date(parcel.fecha_baja),
        sql_number(id_propietario),
        sql_geometry(parcel.geometry_wkt),
        sql_number(parcel.poligono),
        sql_number(parcel.parcela),
        sql_nullable_string(paraje),
        sql_nullable_string(sector),
        sql_nullable_string(termino_municipal),
    ]

    return (
        f"INSERT INTO {database}.{table} ({', '.join(columns)})\n"
        f"VALUES ({', '.join(values)});"
    )


def parse_optional_int(value: str, label: str) -> int | None:
    text = value.strip()
    if not text:
        return None

    try:
        return int(text)
    except ValueError as exc:
        raise ValueError(f"{label} debe ser un numero entero") from exc


class InsertParcelWindow:
    def __init__(self, root: Any) -> None:
        import tkinter as tk
        from tkinter import ttk

        self.tk = tk
        self.root = root
        self.root.title("Generar INSERT ge_parcelas desde PARCELA.SHP")
        self.root.geometry("1180x760")
        self.root.minsize(980, 640)

        self.shp_var = tk.StringVar(value=str(default_shp_path()))
        self.encoding_var = tk.StringVar(value=DEFAULT_ENCODING)
        self.refcat_var = tk.StringVar()
        self.database_var = tk.StringVar(value=DEFAULT_DATABASE)
        self.table_var = tk.StringVar(value=DEFAULT_TABLE)
        self.id_parcela_var = tk.StringVar()
        self.provisional_var = tk.StringVar(value="0")
        self.id_propietario_var = tk.StringVar()
        self.paraje_var = tk.StringVar()
        self.sector_var = tk.StringVar()
        self.termino_var = tk.StringVar(value=DEFAULT_TERMINO_MUNICIPAL)
        self.status_var = tk.StringVar(value="Introduce un REFCAT y pulsa Generar INSERT.")

        root.columnconfigure(0, weight=1)
        root.rowconfigure(1, weight=1)

        form = ttk.Frame(root, padding=12)
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)
        form.columnconfigure(4, weight=1)

        self._add_entry(form, "SHP", self.shp_var, 0, 0, columnspan=4)
        ttk.Button(form, text="Buscar...", command=self.select_shp).grid(row=0, column=5, sticky="ew", padx=(8, 0))

        self._add_entry(form, "REFCAT", self.refcat_var, 1, 0)
        self._add_entry(form, "Encoding", self.encoding_var, 1, 3)

        self._add_entry(form, "Base datos", self.database_var, 2, 0)
        self._add_entry(form, "Tabla", self.table_var, 2, 3)

        self._add_entry(form, "idParcela opcional", self.id_parcela_var, 3, 0)
        self._add_entry(form, "Provisional", self.provisional_var, 3, 3)

        self._add_entry(form, "idPropietario", self.id_propietario_var, 4, 0)
        self._add_entry(form, "Sector", self.sector_var, 4, 3)

        self._add_entry(form, "Paraje", self.paraje_var, 5, 0)
        self._add_entry(form, "Termino municipal", self.termino_var, 5, 3)

        actions = ttk.Frame(form)
        actions.grid(row=6, column=0, columnspan=6, sticky="ew", pady=(10, 0))
        ttk.Button(actions, text="Generar INSERT", command=self.generate_insert).pack(side="left")
        ttk.Button(actions, text="Copiar SQL", command=self.copy_sql).pack(side="left", padx=(8, 0))
        ttk.Button(actions, text="Guardar SQL...", command=self.save_sql).pack(side="left", padx=(8, 0))
        ttk.Button(actions, text="Limpiar", command=self.clear_output).pack(side="left", padx=(8, 0))

        output_frame = ttk.Frame(root, padding=(12, 0, 12, 8))
        output_frame.grid(row=1, column=0, sticky="nsew")
        output_frame.columnconfigure(0, weight=1)
        output_frame.rowconfigure(0, weight=1)

        self.output = tk.Text(output_frame, wrap="none", font=("Menlo", 12))
        y_scroll = ttk.Scrollbar(output_frame, orient="vertical", command=self.output.yview)
        x_scroll = ttk.Scrollbar(output_frame, orient="horizontal", command=self.output.xview)
        self.output.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        self.output.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")

        status = ttk.Label(root, textvariable=self.status_var, anchor="w", padding=(12, 4))
        status.grid(row=2, column=0, sticky="ew")

    def _add_entry(
        self,
        parent: Any,
        label: str,
        variable: Any,
        row: int,
        column: int,
        columnspan: int = 1,
    ) -> None:
        from tkinter import ttk

        ttk.Label(parent, text=label).grid(row=row, column=column, sticky="w", pady=4)
        entry = ttk.Entry(parent, textvariable=variable)
        entry.grid(
            row=row,
            column=column + 1,
            columnspan=columnspan,
            sticky="ew",
            padx=(8, 12),
            pady=4,
        )

    def select_shp(self) -> None:
        from tkinter import filedialog

        current_path = Path(self.shp_var.get()).expanduser()
        initial_dir = current_path.parent if current_path.parent.exists() else project_root()
        selected = filedialog.askopenfilename(
            title="Selecciona PARCELA.SHP",
            initialdir=str(initial_dir),
            filetypes=(("Shapefile", "*.shp *.SHP"), ("Todos los archivos", "*.*")),
        )
        if selected:
            self.shp_var.set(selected)

    def generate_insert(self) -> None:
        from tkinter import messagebox

        try:
            refcat = normalize_refcat(self.refcat_var.get())
            if not refcat:
                raise ValueError("Introduce un REFCAT")

            provisional = parse_optional_int(self.provisional_var.get(), "Provisional")
            id_propietario = parse_optional_int(self.id_propietario_var.get(), "idPropietario")
            parcel = read_parcel_by_refcat(
                Path(self.shp_var.get()).expanduser(),
                refcat,
                self.encoding_var.get().strip() or DEFAULT_ENCODING,
            )
            sql = build_insert_sql(
                parcel=parcel,
                database=self.database_var.get().strip(),
                table=self.table_var.get().strip(),
                id_parcela=self.id_parcela_var.get().strip() or None,
                provisional=0 if provisional is None else provisional,
                id_propietario=id_propietario,
                paraje=self.paraje_var.get(),
                sector=self.sector_var.get(),
                termino_municipal=self.termino_var.get(),
            )
        except Exception as exc:
            self.status_var.set("Error al generar el INSERT.")
            messagebox.showerror("Error", str(exc))
            return

        self.output.delete("1.0", "end")
        self.output.insert("1.0", sql + "\n")
        self.status_var.set(
            "INSERT generado: "
            f"REFCAT={parcel.refcat}, poligono={parcel.poligono}, parcela={parcel.parcela}, "
            f"dimension={parcel.dimension}."
        )

    def current_sql(self) -> str:
        return self.output.get("1.0", "end").strip()

    def copy_sql(self) -> None:
        from tkinter import messagebox

        sql = self.current_sql()
        if not sql:
            messagebox.showwarning("Sin SQL", "Primero genera un INSERT.")
            return

        self.root.clipboard_clear()
        self.root.clipboard_append(sql)
        self.status_var.set("SQL copiado al portapapeles.")

    def save_sql(self) -> None:
        from tkinter import filedialog, messagebox

        sql = self.current_sql()
        if not sql:
            messagebox.showwarning("Sin SQL", "Primero genera un INSERT.")
            return

        refcat = normalize_refcat(self.refcat_var.get()) or "ge_parcela"
        selected = filedialog.asksaveasfilename(
            title="Guardar SQL",
            initialdir=str(project_root()),
            initialfile=f"insert_{refcat}.sql",
            defaultextension=".sql",
            filetypes=(("SQL", "*.sql"), ("Texto", "*.txt"), ("Todos los archivos", "*.*")),
        )
        if not selected:
            return

        Path(selected).write_text(sql + "\n", encoding="utf-8")
        self.status_var.set(f"SQL guardado en: {selected}")

    def clear_output(self) -> None:
        self.output.delete("1.0", "end")
        self.status_var.set("Salida limpiada.")


def main() -> int:
    import tkinter as tk

    root = tk.Tk()
    InsertParcelWindow(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
