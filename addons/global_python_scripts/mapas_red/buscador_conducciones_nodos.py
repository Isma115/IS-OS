from __future__ import annotations

import json
import math
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

import shapefile
import customtkinter as ctk
import tkinter as tk
from pyproj import Transformer
from tkinter import filedialog, messagebox, ttk


APP_DIR = Path(__file__).resolve().parent
APP_CONFIG_PATH = APP_DIR / "app_config.json"
CAPAS_DIR = APP_DIR / "CapasRed_CRPEP"
NODOS_SHP = CAPAS_DIR / "Nodos de la red.shp"
CONDUCCIONES_SHP = CAPAS_DIR / "conduc_nodos.shp"
SOURCE_SRID = 25830
SRID = 4326
COORD_TRANSFORMER = Transformer.from_crs(f"EPSG:{SOURCE_SRID}", f"EPSG:{SRID}", always_xy=True)

ENCODINGS = ("cp1252", "latin1", "utf-8")
ALL_BALSAS = "Todas las balsas"
BALSAS_TO_SECTORS = {
    "Balsa 1": {"1"},
    "Balsa 2": {"2", "6"},
    "Balsa 3": {"3"},
    "Balsa 4": {"4"},
    "Balsa 5": {"5"},
}
BALSAS_TO_DATABASE = {
    "Balsa 1": "hidrasmart_is_b1",
    "Balsa 2": "hidrasmart_is_b2",
    "Balsa 3": "hidrasmart_is_b3",
    "Balsa 4": "hidrasmart_is_b4",
    "Balsa 5": "hidrasmart_is_b5",
}
BALSAS = [ALL_BALSAS, *BALSAS_TO_SECTORS.keys()]

BG = "#06111f"
BG_TOP = "#071a2d"
SURFACE = "#0b1f36"
SURFACE_2 = "#102a46"
SURFACE_3 = "#15395f"
BORDER = "#1e4a73"
TEXT = "#e6f1ff"
TEXT_SOFT = "#a8c1dc"
MUTED = "#6f8daa"
ACCENT = "#38bdf8"
ACCENT_DEEP = "#2563eb"
ACCENT_HOVER = "#1d4ed8"
SUCCESS = "#14b8a6"
NODE_COLOR = "#fb7185"
MAP_BG = "#071827"
MAP_GRID = "#123453"

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")


@dataclass
class Feature:
    attrs: dict[str, Any]
    shape: shapefile.Shape
    wkt: str


@dataclass
class LayerData:
    name: str
    path: Path
    fields: list[str]
    features: list[Feature]


@dataclass
class RecordDifference:
    key: str
    db_record: dict[str, Any]
    shp_record: dict[str, Any]
    diffs: list[tuple[str, Any, Any]]


@dataclass
class ComparisonResult:
    missing_in_db: list[dict[str, Any]]
    missing_in_shp: list[dict[str, Any]]
    different_records: list[RecordDifference]
    duplicate_db_keys: list[str]
    duplicate_shp_keys: list[str]


def read_layer(path: Path, name: str) -> LayerData:
    last_error: Exception | None = None
    for encoding in encodings_for_path(path):
        try:
            reader = shapefile.Reader(str(path), encoding=encoding)
            fields = [field[0] for field in reader.fields if field[0] != "DeletionFlag"]
            features: list[Feature] = []
            for shape_record in reader.iterShapeRecords():
                attrs = dict(zip(fields, list(shape_record.record)))
                wkt = shape_to_wkt(shape_record.shape, attrs)
                features.append(Feature(attrs=attrs, shape=shape_record.shape, wkt=wkt))
            return LayerData(name=name, path=path, fields=fields, features=features)
        except UnicodeDecodeError as exc:
            last_error = exc
    raise RuntimeError(f"No se pudo leer {path.name}: {last_error}")


def encodings_for_path(path: Path) -> tuple[str, ...]:
    cpg_path = path.with_suffix(".cpg")
    if cpg_path.exists():
        cpg = cpg_path.read_text(errors="ignore").strip()
        if cpg:
            normalized = "utf-8" if cpg.upper().replace("-", "") == "UTF8" else cpg
            return tuple(dict.fromkeys((normalized, *ENCODINGS)))
    return ENCODINGS


def clean_value(value: Any) -> Any:
    if value is None:
        return None
    if isinstance(value, str):
        value = value.strip()
        return value or None
    return value


def sql_literal(value: Any) -> str:
    value = clean_value(value)
    if value is None:
        return "NULL"
    if isinstance(value, bool):
        return "1" if value else "0"
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
            return "NULL"
        return str(value)
    escaped = str(value).replace("'", "''")
    return f"'{escaped}'"


def geometry_sql(wkt: str) -> str:
    return f"ST_GeomFromText({sql_literal(wkt)}, {SRID})"


def to_sql_coords(x: float, y: float) -> tuple[float, float]:
    lon, lat = COORD_TRANSFORMER.transform(x, y)
    return float(lon), float(lat)


def point_parts(shape: shapefile.Shape, attrs: dict[str, Any]) -> list[tuple[float, float, float]]:
    if not shape.points:
        return []
    x, y = shape.points[0]
    z_values = getattr(shape, "z", None) or []
    z = attrs.get("Z")
    if clean_value(z) is None and z_values:
        z = z_values[0]
    try:
        z_float = float(z)
    except (TypeError, ValueError):
        z_float = 0.0
    return [(float(x), float(y), z_float)]


def line_parts(shape: shapefile.Shape) -> list[list[tuple[float, float, float]]]:
    points = shape.points or []
    if not points:
        return []
    parts = list(shape.parts) + [len(points)]
    z_values = getattr(shape, "z", None) or []
    all_parts: list[list[tuple[float, float, float]]] = []
    for start, end in zip(parts, parts[1:]):
        part: list[tuple[float, float, float]] = []
        for idx in range(start, end):
            x, y = points[idx]
            z = z_values[idx] if idx < len(z_values) else 0.0
            part.append((float(x), float(y), float(z)))
        if len(part) >= 2:
            all_parts.append(part)
    return all_parts


def fmt_coord(value: float) -> str:
    return f"{value:.6f}".rstrip("0").rstrip(".")


def coords_to_wkt(coords: list[tuple[float, float, float]]) -> str:
    sql_coords = [to_sql_coords(x, y) for x, y, _z in coords]
    return ", ".join(f"{fmt_coord(x)} {fmt_coord(y)}" for x, y in sql_coords)


def shape_to_wkt(shape: shapefile.Shape, attrs: dict[str, Any]) -> str:
    if shape.shapeTypeName.upper().startswith("POINT"):
        points = point_parts(shape, attrs)
        if not points:
            return "POINT EMPTY"
        x, y, _z = points[0]
        x, y = to_sql_coords(x, y)
        return f"POINT ({fmt_coord(x)} {fmt_coord(y)})"

    parts = line_parts(shape)
    if not parts:
        return "LINESTRING EMPTY"
    if len(parts) == 1:
        return f"LINESTRING ({coords_to_wkt(parts[0])})"
    body = ", ".join(f"({coords_to_wkt(part)})" for part in parts)
    return f"MULTILINESTRING ({body})"


def sorted_sectors(*layers: LayerData) -> list[str]:
    values: set[str] = set()
    for layer in layers:
        for feature in layer.features:
            sector = clean_value(feature.attrs.get("SECTOR"))
            if sector is not None:
                values.add(str(sector))

    def key(value: str) -> tuple[int, Any]:
        try:
            return (0, int(float(value)))
        except ValueError:
            return (1, value)

    return sorted(values, key=key)


def feature_sector(feature: Feature) -> str | None:
    value = clean_value(feature.attrs.get("SECTOR"))
    return None if value is None else str(value)


def sectors_for_balsa(balsa: str) -> set[str] | None:
    if balsa == ALL_BALSAS:
        return None
    return BALSAS_TO_SECTORS.get(balsa, set())


def balsa_detail(balsa: str) -> str:
    sectors = sectors_for_balsa(balsa)
    if sectors is None:
        return "todos los sectores"
    return "sectores " + ", ".join(sorted(sectors, key=lambda value: int(value)))


def database_for_balsa(balsa: str) -> str | None:
    return BALSAS_TO_DATABASE.get(balsa)


def matches_balsa(feature: Feature, balsa: str) -> bool:
    sectors = sectors_for_balsa(balsa)
    return sectors is None or feature_sector(feature) in sectors


def qualified_table(database: str, table: str) -> str:
    return f"{database}.{table}"


def load_app_config() -> dict[str, Any]:
    if not APP_CONFIG_PATH.exists():
        return {}
    try:
        content = json.loads(APP_CONFIG_PATH.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}
    return content if isinstance(content, dict) else {}


def save_app_config(config: dict[str, Any]) -> None:
    APP_CONFIG_PATH.write_text(json.dumps(config, indent=2, ensure_ascii=False), encoding="utf-8")


def normalize_connection_form_data(data: dict[str, Any] | None, default_database: str = "") -> dict[str, str]:
    data = data if isinstance(data, dict) else {}
    return {
        "host": str(data.get("host") or "localhost"),
        "port": str(data.get("port") or "3306"),
        "user": str(data.get("user") or ""),
        "password": str(data.get("password") or ""),
        "database": str(data.get("database") or default_database),
        "pem_path": str(data.get("pem_path") or ""),
    }


NODE_FIELD_MAP: tuple[tuple[str, str], ...] = (
    ("idPunto", "CODIGO"),
    ("sector", "SECTOR"),
    ("subsector", "SUBSECTOR"),
    ("descripcion", "DESCRIPC"),
    ("ventosa", "VENTOSA"),
    ("vReg", "V_REG"),
    ("vCorte", "V_CORTE"),
    ("nDemanda", "N_DEMANDA"),
    ("desague", "DESAGUE"),
    ("estado", "ESTADO"),
    ("tipo", "TIPO"),
    ("z", "Z"),
    ("d", "D"),
    ("icc", "ICC"),
    ("iccja", "ICCJA"),
    ("comentario", "Comentario"),
    ("serina", "SERINA"),
    ("ramal", "Ramal"),
    ("tramo", "Tramo"),
    ("maestro", "Maestro"),
    ("geometrygood", "geometrygood"),
)

CONDUCCION_FIELD_MAP: tuple[tuple[str, str], ...] = (
    ("idConduccion", "Code"),
    ("ideRamal", "Ramal"),
    ("idPuntoIn", "NODO_INI"),
    ("idPuntoOut", "NODO_FIN"),
    ("material", "MATERIAL"),
    ("diametro", "DIAMETRO"),
    ("longitud", "Longitud"),
    ("presionN", "P_N"),
    ("geometrygood", "geometrygood"),
)

NUMERIC_COMPARE_FIELDS = {
    "sector",
    "ventosa",
    "vReg",
    "vCorte",
    "nDemanda",
    "desague",
    "z",
    "d",
    "maestro",
    "diametro",
    "longitud",
    "presionN",
}
NUMERIC_COMPARE_TOLERANCE = 1e-4


def feature_to_db_record(feature: Feature, mapping: tuple[tuple[str, str], ...]) -> dict[str, Any]:
    record: dict[str, Any] = {}
    for db_field, shp_field in mapping:
        record[db_field] = feature.wkt if shp_field == "geometrygood" else feature.attrs.get(shp_field)
    return record


def conduccion_record_for_sync(feature: Feature, fallback_id: int) -> dict[str, Any]:
    record = feature_to_db_record(feature, CONDUCCION_FIELD_MAP)
    record["idConduccion"] = clean_value(record.get("idConduccion")) or f"COND-{fallback_id:05d}"
    return record


def normalize_number(value: Any) -> float | None:
    value = clean_value(value)
    if value is None:
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def normalize_geometry_text(value: Any) -> str | None:
    value = clean_value(value)
    if value is None:
        return None
    tokens = re.findall(r"[A-Za-z_]+|[-+]?\d+(?:\.\d+)?", str(value))
    normalized_tokens: list[str] = []
    for token in tokens:
        number = normalize_number(token)
        if number is None:
            normalized_tokens.append(token.upper())
        else:
            normalized_tokens.append(fmt_coord(number))
    return " ".join(normalized_tokens)


def normalized_text(value: Any) -> str | None:
    value = clean_value(value)
    return None if value is None else str(value)


def values_match(field: str, db_value: Any, shp_value: Any) -> bool:
    if field == "geometrygood":
        return normalize_geometry_text(db_value) == normalize_geometry_text(shp_value)
    if field in NUMERIC_COMPARE_FIELDS:
        db_number = normalize_number(db_value)
        shp_number = normalize_number(shp_value)
        if db_number is None or shp_number is None:
            return db_number is None and shp_number is None
        return abs(db_number - shp_number) <= NUMERIC_COMPARE_TOLERANCE
    return normalized_text(db_value) == normalized_text(shp_value)


def format_value(value: Any) -> str:
    value = clean_value(value)
    return "NULL" if value is None else str(value)


def index_records_by_key(records: list[dict[str, Any]], key_field: str) -> tuple[dict[str, dict[str, Any]], list[str]]:
    index: dict[str, dict[str, Any]] = {}
    duplicate_keys: list[str] = []
    for record in records:
        raw_key = normalized_text(record.get(key_field))
        if raw_key is None:
            continue
        if raw_key in index:
            duplicate_keys.append(raw_key)
        index[raw_key] = record
    return index, duplicate_keys


def compare_records(
    db_records: list[dict[str, Any]],
    shp_records: list[dict[str, Any]],
    key_field: str,
    fields: tuple[tuple[str, str], ...],
) -> ComparisonResult:
    db_index, duplicate_db_keys = index_records_by_key(db_records, key_field)
    shp_index, duplicate_shp_keys = index_records_by_key(shp_records, key_field)

    missing_in_db: list[dict[str, Any]] = []
    missing_in_shp: list[dict[str, Any]] = []
    different_records: list[RecordDifference] = []

    for key, shp_record in shp_index.items():
        db_record = db_index.get(key)
        if db_record is None:
            missing_in_db.append(shp_record)
            continue
        diffs: list[tuple[str, Any, Any]] = []
        for db_field, _shp_field in fields:
            if db_field == key_field:
                continue
            db_value = db_record.get(db_field)
            shp_value = shp_record.get(db_field)
            if not values_match(db_field, db_value, shp_value):
                diffs.append((db_field, db_value, shp_value))
        if diffs:
            different_records.append(RecordDifference(key=key, db_record=db_record, shp_record=shp_record, diffs=diffs))

    for key, db_record in db_index.items():
        shp_record = shp_index.get(key)
        if shp_record is None:
            missing_in_shp.append(db_record)
            continue
    return ComparisonResult(
        missing_in_db=missing_in_db,
        missing_in_shp=missing_in_shp,
        different_records=different_records,
        duplicate_db_keys=duplicate_db_keys,
        duplicate_shp_keys=duplicate_shp_keys,
    )


def build_comparison_report(
    title: str,
    key_field: str,
    db_records: list[dict[str, Any]],
    shp_records: list[dict[str, Any]],
    fields: tuple[tuple[str, str], ...],
) -> str:
    comparison = compare_records(db_records, shp_records, key_field, fields)
    lines = [
        title,
        "=" * len(title),
        f"Registros BD: {len(db_records)}",
        f"Registros SHP: {len(shp_records)}",
        f"No encontrados en BD: {len(comparison.missing_in_db)}",
        f"No encontrados en SHP: {len(comparison.missing_in_shp)}",
        f"Con diferencias: {len(comparison.different_records)}",
    ]

    if comparison.duplicate_db_keys:
        lines.append("Claves duplicadas en BD: " + ", ".join(sorted(set(comparison.duplicate_db_keys))))
    if comparison.duplicate_shp_keys:
        lines.append("Claves duplicadas en SHP: " + ", ".join(sorted(set(comparison.duplicate_shp_keys))))

    lines.append("")
    if not comparison.missing_in_db and not comparison.missing_in_shp and not comparison.different_records:
        lines.append("No se han encontrado discrepancias entre la base de datos y el SHP.")
        return "\n".join(lines)

    if comparison.missing_in_db:
        lines.append("Registros presentes en SHP y ausentes en BD")
        lines.append("-" * 41)
        for record in comparison.missing_in_db:
            lines.append(f"{key_field}={format_value(record.get(key_field))}")
        lines.append("")

    if comparison.missing_in_shp:
        lines.append("Registros presentes en BD y ausentes en SHP")
        lines.append("-" * 42)
        for record in comparison.missing_in_shp:
            lines.append(f"{key_field}={format_value(record.get(key_field))}")
        lines.append("")

    if comparison.different_records:
        lines.append("Registros con diferencias")
        lines.append("-" * 25)
        for diff in comparison.different_records:
            lines.append(f"{key_field}={diff.key}")
            for field, db_value, shp_value in diff.diffs:
                lines.append(f"  - {field}: BD={format_value(db_value)} | SHP={format_value(shp_value)}")
            lines.append("")

    return "\n".join(lines).rstrip()


def sql_value_for_field(field: str, value: Any) -> str:
    if field == "geometrygood":
        return geometry_sql(value)
    return sql_literal(value)


def build_insert_sql(
    database: str,
    table: str,
    record: dict[str, Any],
    fields: tuple[tuple[str, str], ...],
) -> str:
    column_names = [db_field for db_field, _shp_field in fields]
    values = [sql_value_for_field(db_field, record.get(db_field)) for db_field in column_names]
    return (
        f"INSERT INTO {qualified_table(database, table)} "
        f"({', '.join(column_names)}) VALUES ({', '.join(values)});"
    )


def build_update_sql(
    database: str,
    table: str,
    key_field: str,
    record: dict[str, Any],
    changed_fields: list[str],
) -> str:
    assignments = [f"{field} = {sql_value_for_field(field, record.get(field))}" for field in changed_fields]
    return (
        f"UPDATE {qualified_table(database, table)} "
        f"SET {', '.join(assignments)} "
        f"WHERE {key_field} = {sql_literal(record.get(key_field))};"
    )


def build_sync_sql_report(
    title: str,
    database: str,
    table: str,
    key_field: str,
    fields: tuple[tuple[str, str], ...],
    comparison: ComparisonResult,
) -> str:
    lines = [
        title,
        "=" * len(title),
        f"-- Tabla destino: {qualified_table(database, table)}",
        f"-- INSERT: {len(comparison.missing_in_db)}",
        f"-- UPDATE: {len(comparison.different_records)}",
        "-- No se generan DELETE para registros ausentes en SHP.",
        "",
    ]

    if not comparison.missing_in_db and not comparison.different_records:
        lines.append("-- No hacen falta INSERT ni UPDATE.")
        return "\n".join(lines)

    if comparison.missing_in_db:
        lines.append("-- INSERT")
        for record in comparison.missing_in_db:
            lines.append(build_insert_sql(database, table, record, fields))
        lines.append("")

    if comparison.different_records:
        lines.append("-- UPDATE")
        for diff in comparison.different_records:
            changed_fields = [field for field, _db_value, _shp_value in diff.diffs]
            lines.append(build_update_sql(database, table, key_field, diff.shp_record, changed_fields))
        lines.append("")

    return "\n".join(lines).rstrip()


class UpdateWindow(ctk.CTkToplevel):
    def __init__(self, parent: "App") -> None:
        super().__init__(parent)
        self.parent = parent
        self.title("Actualizar - Comparar BD vs SHP")
        self.geometry("1180x860")
        self.minsize(940, 680)
        self.configure(fg_color=BG)

        saved_connection = parent.get_saved_update_connection_data()
        self.host_var = tk.StringVar(value=saved_connection["host"])
        self.port_var = tk.StringVar(value=saved_connection["port"])
        self.user_var = tk.StringVar(value=saved_connection["user"])
        self.password_var = tk.StringVar(value=saved_connection["password"])
        self.database_var = tk.StringVar(value=saved_connection["database"])
        self.pem_var = tk.StringVar(value=saved_connection["pem_path"])
        self.balsa_var = tk.StringVar(value=parent.balsa_var.get())
        self.status_var = tk.StringVar(value="Consultas limitadas a ge_puntos_red y ge_conducciones")

        self.compare_button: ctk.CTkButton
        self.output_text: ctk.CTkTextbox
        self.last_sync_sql = ""

        self.build_ui()
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.lift()

    def build_ui(self) -> None:
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.pack(fill="x", padx=22, pady=(20, 12))
        ctk.CTkLabel(
            header,
            text="Actualizar",
            text_color=TEXT,
            font=ctk.CTkFont(size=26, weight="bold"),
        ).pack(anchor="w")
        ctk.CTkLabel(
            header,
            text="Conecta por SSL opcional con PEM y ejecuta solo SELECT sobre ge_puntos_red y ge_conducciones.",
            text_color=TEXT_SOFT,
            font=ctk.CTkFont(size=13),
        ).pack(anchor="w", pady=(3, 0))

        form = ctk.CTkFrame(self, fg_color=SURFACE, corner_radius=5, border_width=1, border_color=BORDER)
        form.pack(fill="x", padx=22, pady=(0, 14))
        form.grid_columnconfigure((1, 3), weight=1)
        form.grid_columnconfigure(5, weight=0)

        self.add_form_field(form, "Host", self.host_var, 0, 0)
        self.add_form_field(form, "Puerto", self.port_var, 0, 2)
        self.add_form_field(form, "Usuario", self.user_var, 1, 0)
        self.add_form_field(form, "Password", self.password_var, 1, 2, show="*")
        self.add_form_field(form, "Base de datos", self.database_var, 2, 0)

        ctk.CTkLabel(
            form,
            text="Balsa SHP",
            text_color=TEXT,
            font=ctk.CTkFont(size=13, weight="bold"),
        ).grid(row=2, column=2, sticky="w", padx=(18, 10), pady=(6, 6))
        balsa_combo = ctk.CTkComboBox(
            form,
            values=self.parent.balsas,
            variable=self.balsa_var,
            fg_color=SURFACE_2,
            border_color=BORDER,
            button_color=ACCENT_DEEP,
            button_hover_color=ACCENT_HOVER,
            dropdown_fg_color=SURFACE,
            dropdown_hover_color=SURFACE_3,
            dropdown_text_color=TEXT,
            text_color=TEXT,
            state="readonly",
            height=36,
            corner_radius=4,
        )
        balsa_combo.grid(row=2, column=3, sticky="ew", padx=(0, 18), pady=(6, 6))

        ctk.CTkLabel(
            form,
            text="Fichero PEM",
            text_color=TEXT,
            font=ctk.CTkFont(size=13, weight="bold"),
        ).grid(row=3, column=0, sticky="w", padx=(18, 10), pady=(6, 16))
        pem_entry = ctk.CTkEntry(
            form,
            textvariable=self.pem_var,
            fg_color=SURFACE_2,
            border_color=BORDER,
            text_color=TEXT,
            corner_radius=4,
            height=36,
        )
        pem_entry.grid(row=3, column=1, columnspan=3, sticky="ew", padx=(0, 10), pady=(6, 16))
        ctk.CTkButton(
            form,
            text="Buscar",
            command=self.pick_pem_file,
            fg_color=SURFACE_3,
            hover_color=BORDER,
            corner_radius=4,
            width=92,
            height=36,
            font=ctk.CTkFont(size=12, weight="bold"),
        ).grid(row=3, column=4, sticky="e", padx=(0, 18), pady=(6, 16))

        actions = ctk.CTkFrame(self, fg_color="transparent")
        actions.pack(fill="x", padx=22, pady=(0, 10))
        self.compare_button = ctk.CTkButton(
            actions,
            text="Comparar",
            command=self.compare_database_against_shp,
            fg_color=ACCENT_DEEP,
            hover_color=ACCENT_HOVER,
            corner_radius=4,
            width=120,
            height=38,
            font=ctk.CTkFont(size=13, weight="bold"),
        )
        self.compare_button.pack(side="left")
        ctk.CTkButton(
            actions,
            text="Copiar resultado",
            command=self.copy_report,
            fg_color=SUCCESS,
            hover_color="#0d9488",
            text_color="#042f2e",
            corner_radius=4,
            width=132,
            height=38,
            font=ctk.CTkFont(size=13, weight="bold"),
        ).pack(side="left", padx=(8, 0))
        ctk.CTkButton(
            actions,
            text="Copiar SQL",
            command=self.copy_sync_sql,
            fg_color=SURFACE_3,
            hover_color=BORDER,
            corner_radius=4,
            width=120,
            height=38,
            font=ctk.CTkFont(size=13, weight="bold"),
        ).pack(side="left", padx=(8, 0))
        ctk.CTkLabel(
            actions,
            textvariable=self.status_var,
            text_color=TEXT_SOFT,
            fg_color=SURFACE,
            corner_radius=5,
            padx=12,
            pady=8,
        ).pack(side="right")

        self.output_text = ctk.CTkTextbox(
            self,
            wrap="word",
            font=ctk.CTkFont(family="Menlo", size=12),
            fg_color="#03101f",
            text_color="#dbeafe",
            scrollbar_button_color=SURFACE_3,
            scrollbar_button_hover_color=BORDER,
            corner_radius=4,
            border_width=1,
            border_color="#123453",
        )
        self.output_text.pack(fill="both", expand=True, padx=22, pady=(0, 22))
        self.output_text.insert(
            "1.0",
            "-- El SQL de sincronización se mostrará aquí tras pulsar Comparar.\n",
        )

    def add_form_field(
        self,
        parent: tk.Widget,
        label: str,
        variable: tk.StringVar,
        row: int,
        column: int,
        show: str | None = None,
    ) -> None:
        ctk.CTkLabel(
            parent,
            text=label,
            text_color=TEXT,
            font=ctk.CTkFont(size=13, weight="bold"),
        ).grid(row=row, column=column, sticky="w", padx=(18, 10), pady=(16 if row == 0 else 6, 6))
        entry = ctk.CTkEntry(
            parent,
            textvariable=variable,
            show=show,
            fg_color=SURFACE_2,
            border_color=BORDER,
            text_color=TEXT,
            corner_radius=4,
            height=36,
        )
        entry.grid(row=row, column=column + 1, sticky="ew", padx=(0, 18), pady=(16 if row == 0 else 6, 6))

    def pick_pem_file(self) -> None:
        path = filedialog.askopenfilename(
            title="Seleccionar fichero PEM",
            filetypes=[("PEM", "*.pem"), ("Todos los archivos", "*.*")],
        )
        if path:
            self.pem_var.set(path)

    def set_output(self, text: str) -> None:
        self.output_text.delete("1.0", "end")
        self.output_text.insert("1.0", text)

    def copy_report(self) -> None:
        text = self.output_text.get("1.0", "end-1c").strip()
        if not text:
            return
        self.parent.copy_text_to_clipboard(text)
        self.status_var.set("Resultado copiado al portapapeles")

    def copy_sync_sql(self) -> None:
        if not self.last_sync_sql.strip():
            self.status_var.set("No hay SQL generado")
            return
        self.parent.copy_text_to_clipboard(self.last_sync_sql)
        self.status_var.set("SQL copiado al portapapeles")

    def current_connection_form_data(self) -> dict[str, str]:
        return {
            "host": self.host_var.get().strip(),
            "port": self.port_var.get().strip(),
            "user": self.user_var.get().strip(),
            "password": self.password_var.get(),
            "database": self.database_var.get().strip(),
            "pem_path": self.pem_var.get().strip(),
        }

    def persist_connection_form_data(self) -> None:
        self.parent.save_update_connection_data(self.current_connection_form_data())

    def on_close(self) -> None:
        self.persist_connection_form_data()
        self.destroy()

    def connection_settings(self) -> dict[str, Any]:
        form_data = self.current_connection_form_data()
        host = form_data["host"]
        port_text = form_data["port"]
        user = form_data["user"]
        password = form_data["password"]
        database = form_data["database"]
        pem_path = form_data["pem_path"]

        if not host or not port_text or not user or not database:
            raise ValueError("Host, puerto, usuario y base de datos son obligatorios.")
        try:
            port = int(port_text)
        except ValueError as exc:
            raise ValueError("El puerto debe ser numérico.") from exc
        if pem_path and not Path(pem_path).is_file():
            raise ValueError("El fichero PEM indicado no existe.")

        settings: dict[str, Any] = {
            "host": host,
            "port": port,
            "user": user,
            "password": password,
            "database": database,
            "charset": "utf8mb4",
        }
        if pem_path:
            settings["ssl"] = {"ca": pem_path}
        return settings

    def fetch_table_data(self, connection: Any, table: str) -> list[dict[str, Any]]:
        queries = {
            "ge_puntos_red": (
                "SELECT idPunto, sector, subsector, descripcion, ventosa, vReg, vCorte, "
                "nDemanda, desague, estado, tipo, z, d, icc, iccja, comentario, serina, "
                "ramal, tramo, maestro, ST_AsText(geometrygood) AS geometrygood "
                "FROM ge_puntos_red"
            ),
            "ge_conducciones": (
                "SELECT idConduccion, ideRamal, idPuntoIn, idPuntoOut, material, diametro, "
                "longitud, presionN, ST_AsText(geometrygood) AS geometrygood "
                "FROM ge_conducciones"
            ),
        }
        query = queries[table]
        with connection.cursor() as cursor:
            cursor.execute(query)
            return list(cursor.fetchall())

    def compare_database_against_shp(self) -> None:
        try:
            import pymysql
        except ModuleNotFoundError as exc:
            messagebox.showerror("Actualizar", f"No se ha encontrado pymysql en este entorno.\n{exc}")
            return

        try:
            settings = self.connection_settings()
        except ValueError as exc:
            messagebox.showerror("Actualizar", str(exc))
            return

        self.persist_connection_form_data()
        self.last_sync_sql = ""

        self.compare_button.configure(state="disabled", text="Comparando...")
        self.status_var.set("Conectando y consultando tablas...")
        self.update_idletasks()

        try:
            connection = pymysql.connect(cursorclass=pymysql.cursors.DictCursor, **settings)
            with connection:
                db_nodos = self.fetch_table_data(connection, "ge_puntos_red")
                db_conducciones = self.fetch_table_data(connection, "ge_conducciones")
        except Exception as exc:
            messagebox.showerror("Actualizar", f"No se pudo conectar o consultar la base de datos.\n{exc}")
            self.status_var.set("Error de conexión o consulta")
            self.compare_button.configure(state="normal", text="Comparar")
            return

        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        shp_balsa = self.balsa_var.get()
        shp_nodos, shp_conducciones = self.parent.features_for_balsa(shp_balsa)
        shp_nodos_records = [feature_to_db_record(feature, NODE_FIELD_MAP) for feature in shp_nodos]
        shp_conducciones_records = [
            conduccion_record_for_sync(feature, idx) for idx, feature in enumerate(shp_conducciones, start=1)
        ]

        nodos_comparison = compare_records(db_nodos, shp_nodos_records, "idPunto", NODE_FIELD_MAP)
        conducciones_comparison = compare_records(
            db_conducciones,
            shp_conducciones_records,
            "idConduccion",
            CONDUCCION_FIELD_MAP,
        )

        sync_sql_parts = [
            f"-- SQL de sincronización generado {timestamp}",
            f"-- Base de datos: {settings['database']}",
            f"-- Balsa SHP: {shp_balsa}",
            "",
            build_sync_sql_report(
                "SQL ge_puntos_red",
                settings["database"],
                "ge_puntos_red",
                "idPunto",
                NODE_FIELD_MAP,
                nodos_comparison,
            ),
            "",
            build_sync_sql_report(
                "SQL ge_conducciones",
                settings["database"],
                "ge_conducciones",
                "idConduccion",
                CONDUCCION_FIELD_MAP,
                conducciones_comparison,
            ),
        ]
        self.last_sync_sql = "\n".join(sync_sql_parts).strip()

        self.set_output(self.last_sync_sql)
        self.status_var.set("Comparación y SQL generados")
        self.compare_button.configure(state="normal", text="Comparar")


def nodo_insert(feature: Feature, database: str) -> str:
    attrs = feature.attrs
    values = [
        sql_literal(attrs.get("CODIGO")),
        sql_literal(attrs.get("SECTOR")),
        sql_literal(attrs.get("SUBSECTOR")),
        sql_literal(attrs.get("DESCRIPC")),
        sql_literal(attrs.get("VENTOSA")),
        sql_literal(attrs.get("V_REG")),
        sql_literal(attrs.get("V_CORTE")),
        sql_literal(attrs.get("N_DEMANDA")),
        sql_literal(attrs.get("DESAGUE")),
        sql_literal(attrs.get("ESTADO")),
        sql_literal(attrs.get("TIPO")),
        sql_literal(attrs.get("Z")),
        sql_literal(attrs.get("D")),
        sql_literal(attrs.get("ICC")),
        sql_literal(attrs.get("ICCJA")),
        sql_literal(attrs.get("Comentario")),
        sql_literal(attrs.get("SERINA")),
        sql_literal(attrs.get("Ramal")),
        sql_literal(attrs.get("Tramo")),
        sql_literal(attrs.get("Maestro")),
        geometry_sql(feature.wkt),
    ]
    return (
        f"INSERT IGNORE INTO {qualified_table(database, 'ge_puntos_red')} "
        "(idPunto, sector, subsector, descripcion, ventosa, vReg, vCorte, nDemanda, desague, estado, tipo, z, d, "
        "icc, iccja, comentario, serina, ramal, tramo, maestro, geometrygood) "
        f"VALUES ({', '.join(values)});"
    )


def conduccion_insert(feature: Feature, fallback_id: int, database: str) -> str:
    attrs = feature.attrs
    conduccion_id = clean_value(attrs.get("Code")) or f"COND-{fallback_id:05d}"
    values = [
        sql_literal(conduccion_id),
        sql_literal(attrs.get("Ramal")),
        sql_literal(attrs.get("NODO_INI")),
        sql_literal(attrs.get("NODO_FIN")),
        sql_literal(attrs.get("MATERIAL")),
        sql_literal(attrs.get("DIAMETRO")),
        sql_literal(attrs.get("Longitud")),
        sql_literal(attrs.get("P_N")),
        geometry_sql(feature.wkt),
    ]
    return (
        f"INSERT IGNORE INTO {qualified_table(database, 'ge_conducciones')} "
        "(idConduccion, ideRamal, idPuntoIn, idPuntoOut, material, diametro, longitud, presionN, geometrygood) "
        f"VALUES ({', '.join(values)});"
    )


class ScrollableTree(ttk.Frame):
    def __init__(self, parent: tk.Widget, columns: list[str]) -> None:
        super().__init__(parent, style="Panel.TFrame", padding=8)
        self.columns = columns
        self.tree = ttk.Treeview(self, columns=columns, show="headings", height=12)
        yscroll = ttk.Scrollbar(self, orient="vertical", command=self.tree.yview)
        xscroll = ttk.Scrollbar(self, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)

        for column in columns:
            self.tree.heading(column, text=column)
            width = 130 if column != "geometrygood" else 340
            self.tree.column(column, width=width, minwidth=80, anchor="w", stretch=True)
        self.tree.tag_configure("odd", background=SURFACE)
        self.tree.tag_configure("even", background=BG_TOP)

    def load_features(self, features: list[Feature], fields: list[str]) -> None:
        self.tree.delete(*self.tree.get_children())
        for idx, feature in enumerate(features):
            values = []
            for field in fields:
                raw_value = feature.wkt if field == "geometrygood" else feature.attrs.get(field)
                text = "" if raw_value is None else str(raw_value)
                if len(text) > 160:
                    text = f"{text[:157]}..."
                values.append(text)
            tag = "even" if idx % 2 == 0 else "odd"
            self.tree.insert("", "end", values=values, tags=(tag,))


class MapWindow(ctk.CTkToplevel):
    def __init__(self, parent: ctk.CTk, nodos: list[Feature], conducciones: list[Feature], balsa: str) -> None:
        super().__init__(parent)
        self.title(f"Mapa de red - {balsa}")
        self.geometry("1100x760")
        self.minsize(780, 520)
        self.configure(fg_color=BG)
        self.nodos = nodos
        self.conducciones = conducciones
        self.balsa = balsa
        self.line_items = self.build_line_items(conducciones)
        self.node_items = self.build_node_items(nodos)
        self.view_bbox: tuple[float, float, float, float] | None = None
        self.drag_start: tuple[int, int] | None = None
        self.redraw_job: str | None = None

        toolbar = ctk.CTkFrame(self, fg_color=SURFACE, corner_radius=5, border_width=1, border_color=BORDER)
        toolbar.pack(fill="x", padx=14, pady=14)
        ctk.CTkLabel(
            toolbar,
            text=f"{balsa} ({balsa_detail(balsa)})   Conducciones: {len(conducciones)}   Nodos: {len(nodos)}",
            text_color=TEXT,
            font=ctk.CTkFont(size=15, weight="bold"),
        ).pack(side="left", padx=16, pady=12)
        ctk.CTkButton(
            toolbar,
            text="Ajustar vista",
            command=self.fit_to_data,
            fg_color=SURFACE_3,
            hover_color=BORDER,
            corner_radius=4,
            height=36,
        ).pack(side="right", padx=16, pady=12)

        self.canvas = tk.Canvas(self, background=MAP_BG, highlightthickness=0)
        self.canvas.pack(fill="both", expand=True, padx=14, pady=(0, 14))
        self.canvas.bind("<Configure>", lambda _event: self.schedule_redraw())
        self.canvas.bind("<MouseWheel>", self.on_mouse_wheel)
        self.canvas.bind("<ButtonPress-1>", self.on_drag_start)
        self.canvas.bind("<B1-Motion>", self.on_drag_move)

        self.fit_to_data()

    def build_line_items(self, conducciones: list[Feature]) -> list[tuple[tuple[float, float, float, float], list[tuple[float, float, float]]]]:
        items: list[tuple[tuple[float, float, float, float], list[tuple[float, float, float]]]] = []
        for feature in conducciones:
            for part in line_parts(feature.shape):
                xs = [point[0] for point in part]
                ys = [point[1] for point in part]
                items.append(((min(xs), min(ys), max(xs), max(ys)), part))
        return items

    def build_node_items(self, nodos: list[Feature]) -> list[tuple[float, float, float]]:
        items: list[tuple[float, float, float]] = []
        for feature in nodos:
            items.extend(point_parts(feature.shape, feature.attrs))
        return items

    def data_bbox(self) -> tuple[float, float, float, float] | None:
        boxes: list[tuple[float, float, float, float]] = []
        boxes.extend(bbox for bbox, _part in self.line_items)
        for x, y, _z in self.node_items:
            boxes.append((x, y, x, y))
        if not boxes:
            return None
        min_x = min(box[0] for box in boxes)
        min_y = min(box[1] for box in boxes)
        max_x = max(box[2] for box in boxes)
        max_y = max(box[3] for box in boxes)
        if min_x == max_x:
            min_x -= 1
            max_x += 1
        if min_y == max_y:
            min_y -= 1
            max_y += 1
        return (min_x, min_y, max_x, max_y)

    def fit_to_data(self) -> None:
        bbox = self.data_bbox()
        if bbox is None:
            self.view_bbox = None
        else:
            min_x, min_y, max_x, max_y = bbox
            pad_x = (max_x - min_x) * 0.05
            pad_y = (max_y - min_y) * 0.05
            self.view_bbox = (min_x - pad_x, min_y - pad_y, max_x + pad_x, max_y + pad_y)
        self.redraw()

    def transform(self) -> tuple[float, float, float, int, int]:
        assert self.view_bbox is not None
        width = max(self.canvas.winfo_width(), 1)
        height = max(self.canvas.winfo_height(), 1)
        min_x, min_y, max_x, max_y = self.view_bbox
        world_width = max(max_x - min_x, 1)
        world_height = max(max_y - min_y, 1)
        scale = min(width / world_width, height / world_height)
        drawn_width = world_width * scale
        drawn_height = world_height * scale
        offset_x = (width - drawn_width) / 2
        offset_y = (height - drawn_height) / 2
        return scale, offset_x, offset_y, width, height

    def to_canvas(self, x: float, y: float) -> tuple[float, float]:
        assert self.view_bbox is not None
        min_x, min_y, max_x, max_y = self.view_bbox
        scale, offset_x, offset_y, _width, height = self.transform()
        canvas_x = offset_x + (x - min_x) * scale
        canvas_y = height - offset_y - (y - min_y) * scale
        return canvas_x, canvas_y

    def to_world(self, canvas_x: float, canvas_y: float) -> tuple[float, float]:
        assert self.view_bbox is not None
        min_x, min_y, max_x, max_y = self.view_bbox
        scale, offset_x, offset_y, _width, height = self.transform()
        x = min_x + (canvas_x - offset_x) / scale
        y = min_y + (height - offset_y - canvas_y) / scale
        return x, y

    def schedule_redraw(self) -> None:
        if self.redraw_job is not None:
            self.after_cancel(self.redraw_job)
        self.redraw_job = self.after(35, self.redraw)

    def bbox_visible(self, bbox: tuple[float, float, float, float]) -> bool:
        if self.view_bbox is None:
            return True
        min_x, min_y, max_x, max_y = self.view_bbox
        box_min_x, box_min_y, box_max_x, box_max_y = bbox
        return not (box_max_x < min_x or box_min_x > max_x or box_max_y < min_y or box_min_y > max_y)

    def redraw(self) -> None:
        self.redraw_job = None
        self.canvas.delete("all")
        width = self.canvas.winfo_width()
        height = self.canvas.winfo_height()
        if self.view_bbox is None or width <= 1 or height <= 1:
            self.canvas.create_text(width / 2, height / 2, text="No hay geometrías para mostrar", fill=TEXT_SOFT)
            return

        self.draw_grid()
        for bbox, part in self.line_items:
            if not self.bbox_visible(bbox):
                continue
            coords: list[float] = []
            last_canvas: tuple[float, float] | None = None
            for idx, (x, y, _z) in enumerate(part):
                canvas_x, canvas_y = self.to_canvas(x, y)
                is_last = idx == len(part) - 1
                if last_canvas is not None and not is_last:
                    dx = abs(canvas_x - last_canvas[0])
                    dy = abs(canvas_y - last_canvas[1])
                    if dx < 0.8 and dy < 0.8:
                        continue
                coords.extend((canvas_x, canvas_y))
                last_canvas = (canvas_x, canvas_y)
            if len(coords) >= 4:
                self.canvas.create_line(*coords, fill=ACCENT, width=1.8, capstyle=tk.ROUND, joinstyle=tk.ROUND)

        min_x, min_y, max_x, max_y = self.view_bbox
        compact_nodes = len(self.node_items) > 2500
        radius = 2 if compact_nodes else 3
        for x, y, _z in self.node_items:
            if x < min_x or x > max_x or y < min_y or y > max_y:
                continue
            canvas_x, canvas_y = self.to_canvas(x, y)
            if compact_nodes:
                self.canvas.create_rectangle(
                    canvas_x - radius,
                    canvas_y - radius,
                    canvas_x + radius,
                    canvas_y + radius,
                    fill=NODE_COLOR,
                    outline="",
                )
            else:
                self.canvas.create_oval(
                    canvas_x - radius,
                    canvas_y - radius,
                    canvas_x + radius,
                    canvas_y + radius,
                    fill=NODE_COLOR,
                    outline="#fecdd3",
                    width=0.7,
                )
        self.draw_legend()

    def draw_grid(self) -> None:
        width = self.canvas.winfo_width()
        height = self.canvas.winfo_height()
        for idx in range(1, 6):
            x = width * idx / 6
            y = height * idx / 6
            self.canvas.create_line(x, 0, x, height, fill=MAP_GRID)
            self.canvas.create_line(0, y, width, y, fill=MAP_GRID)

    def draw_legend(self) -> None:
        self.canvas.create_rectangle(16, 16, 228, 86, fill=SURFACE, outline=BORDER)
        self.canvas.create_line(34, 40, 74, 40, fill=ACCENT, width=3)
        self.canvas.create_text(88, 40, text="Conducciones", anchor="w", fill=TEXT)
        self.canvas.create_oval(48, 61, 60, 73, fill=NODE_COLOR, outline="#fecdd3")
        self.canvas.create_text(88, 67, text="Nodos", anchor="w", fill=TEXT)

    def on_mouse_wheel(self, event: tk.Event) -> None:
        if self.view_bbox is None:
            return
        factor = 0.82 if event.delta > 0 else 1.22
        center_x, center_y = self.to_world(event.x, event.y)
        min_x, min_y, max_x, max_y = self.view_bbox
        new_width = (max_x - min_x) * factor
        new_height = (max_y - min_y) * factor
        rel_x = (center_x - min_x) / (max_x - min_x)
        rel_y = (center_y - min_y) / (max_y - min_y)
        new_min_x = center_x - new_width * rel_x
        new_max_x = new_min_x + new_width
        new_min_y = center_y - new_height * rel_y
        new_max_y = new_min_y + new_height
        self.view_bbox = (new_min_x, new_min_y, new_max_x, new_max_y)
        self.schedule_redraw()

    def on_drag_start(self, event: tk.Event) -> None:
        self.drag_start = (event.x, event.y)

    def on_drag_move(self, event: tk.Event) -> None:
        if self.view_bbox is None or self.drag_start is None:
            return
        last_x, last_y = self.drag_start
        world_last = self.to_world(last_x, last_y)
        world_now = self.to_world(event.x, event.y)
        dx = world_last[0] - world_now[0]
        dy = world_last[1] - world_now[1]
        min_x, min_y, max_x, max_y = self.view_bbox
        self.view_bbox = (min_x + dx, min_y + dy, max_x + dx, max_y + dy)
        self.drag_start = (event.x, event.y)
        self.schedule_redraw()


class App(ctk.CTk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Buscador de conducciones y nodos")
        self.geometry("1450x900")
        self.minsize(1100, 720)
        self.configure(fg_color=BG)
        self.style = ttk.Style(self)
        self.configure_style()
        self.app_config = load_app_config()

        self.nodos = read_layer(NODOS_SHP, "Nodos")
        self.conducciones = read_layer(CONDUCCIONES_SHP, "Conducciones")
        self.sectors = sorted_sectors(self.nodos, self.conducciones)
        self.balsas = BALSAS
        default_balsa = self.balsas[1] if len(self.balsas) > 1 else ALL_BALSAS
        self.balsa_var = tk.StringVar(value=default_balsa)
        self.status_var = tk.StringVar()

        self.nodos_table: ScrollableTree
        self.conducciones_table: ScrollableTree
        self.nodos_sql_text: ctk.CTkTextbox
        self.conducciones_sql_text: ctk.CTkTextbox
        self.sql_panels: dict[str, ctk.CTkFrame] = {}
        self.sql_toggle_buttons: dict[str, ctk.CTkButton] = {}
        self.sql_panel_rows: dict[str, int] = {}
        self.sql_textboxes: dict[str, ctk.CTkTextbox] = {}
        self.sql_panel_titles: dict[str, str] = {}
        self.expanded_sql_panel: str | None = None
        self.nodos_count_var = tk.StringVar()
        self.conducciones_count_var = tk.StringVar()
        self.balsa_count_var = tk.StringVar(value=str(len(BALSAS_TO_SECTORS)))

        self.build_ui()
        self.refresh_tables()
        self.generate_sql()

    def get_saved_update_connection_data(self) -> dict[str, str]:
        default_database = database_for_balsa(self.balsa_var.get()) or ""
        return normalize_connection_form_data(self.app_config.get("update_connection"), default_database)

    def save_update_connection_data(self, data: dict[str, Any]) -> None:
        self.app_config["update_connection"] = normalize_connection_form_data(data)
        save_app_config(self.app_config)

    def configure_style(self) -> None:
        self.style.theme_use("clam")
        self.style.configure(".", font=("Helvetica", 11))
        self.style.configure("TFrame", background=BG)
        self.style.configure("Panel.TFrame", background=SURFACE)
        self.style.configure("SoftPanel.TFrame", background=SURFACE_2)
        self.style.configure("TLabel", background=BG, foreground=TEXT)
        self.style.configure("Header.TLabel", background=BG, foreground=TEXT, font=("Helvetica", 24, "bold"))
        self.style.configure("Subheader.TLabel", background=BG, foreground=TEXT_SOFT, font=("Helvetica", 11))
        self.style.configure("PanelTitle.TLabel", background=SURFACE, foreground=TEXT, font=("Helvetica", 13, "bold"))
        self.style.configure("PanelHint.TLabel", background=SURFACE, foreground=TEXT_SOFT, font=("Helvetica", 10))
        self.style.configure("MetricLabel.TLabel", background=SURFACE_2, foreground=TEXT_SOFT, font=("Helvetica", 10, "bold"))
        self.style.configure("MetricValue.TLabel", background=SURFACE_2, foreground=TEXT, font=("Helvetica", 22, "bold"))
        self.style.configure("Badge.TLabel", background=SURFACE_3, foreground=ACCENT, font=("Helvetica", 10, "bold"), padding=(10, 4))
        self.style.configure("TButton", padding=(14, 8), font=("Helvetica", 11, "bold"), borderwidth=0)
        self.style.configure("Primary.TButton", background=ACCENT_DEEP, foreground="#ffffff")
        self.style.map("Primary.TButton", background=[("active", ACCENT_HOVER), ("pressed", "#1e40af")])
        self.style.configure("Secondary.TButton", background=SURFACE_3, foreground=TEXT)
        self.style.map("Secondary.TButton", background=[("active", BORDER), ("pressed", "#17395c")])
        self.style.configure("Accent.TButton", background=SUCCESS, foreground="#042f2e")
        self.style.map("Accent.TButton", background=[("active", "#0d9488"), ("pressed", "#0f766e")])
        self.style.configure(
            "TCombobox",
            fieldbackground=SURFACE_2,
            background=SURFACE_3,
            foreground=TEXT,
            arrowcolor=ACCENT,
            bordercolor=BORDER,
            lightcolor=BORDER,
            darkcolor=BORDER,
            padding=(8, 5),
        )
        self.option_add("*TCombobox*Listbox.background", SURFACE)
        self.option_add("*TCombobox*Listbox.foreground", TEXT)
        self.option_add("*TCombobox*Listbox.selectBackground", ACCENT_DEEP)
        self.option_add("*TCombobox*Listbox.selectForeground", "#ffffff")
        self.style.configure(
            "Treeview",
            rowheight=34,
            font=("Helvetica", 11),
            fieldbackground=SURFACE,
            background=SURFACE,
            foreground=TEXT,
            bordercolor=BORDER,
            lightcolor=BORDER,
            darkcolor=BORDER,
        )
        self.style.map("Treeview", background=[("selected", ACCENT_DEEP)], foreground=[("selected", "#ffffff")])
        self.style.configure("Treeview.Heading", font=("Helvetica", 11, "bold"), background=SURFACE_3, foreground=TEXT, borderwidth=1, relief="raised")
        self.style.map("Treeview.Heading", background=[("active", BORDER)])
        self.style.configure("TNotebook", background=BG, borderwidth=0)
        self.style.configure("TNotebook.Tab", padding=(16, 9), font=("Helvetica", 11, "bold"), background=SURFACE_2, foreground=TEXT_SOFT)
        self.style.map("TNotebook.Tab", background=[("selected", SURFACE)], foreground=[("selected", ACCENT)])
        self.style.configure("Vertical.TScrollbar", background=SURFACE_3, troughcolor=SURFACE, bordercolor=SURFACE, arrowcolor=TEXT_SOFT)
        self.style.configure("Horizontal.TScrollbar", background=SURFACE_3, troughcolor=SURFACE, bordercolor=SURFACE, arrowcolor=TEXT_SOFT)
        self.style.configure("TPanedwindow", background=BG)

    def build_ui(self) -> None:
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.pack(fill="x", padx=24, pady=(22, 12))
        header.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(
            header,
            text="Buscador de conducciones y nodos",
            text_color=TEXT,
            font=ctk.CTkFont(size=28, weight="bold"),
        ).grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(
            header,
            text=f"{CAPAS_DIR.name} - SHP EPSG:{SOURCE_SRID} -> SQL EPSG:{SRID} - tablas ge_puntos_red y ge_conducciones",
            text_color=TEXT_SOFT,
            font=ctk.CTkFont(size=13),
        ).grid(row=1, column=0, sticky="w", pady=(3, 0))
        ctk.CTkLabel(
            header,
            text="SHP -> SQL",
            text_color=ACCENT,
            fg_color=SURFACE_3,
            corner_radius=4,
            width=104,
            height=34,
            font=ctk.CTkFont(size=12, weight="bold"),
        ).grid(row=0, column=1, rowspan=2, sticky="e")

        controls = ctk.CTkFrame(self, fg_color=SURFACE, corner_radius=5, border_width=1, border_color=BORDER)
        controls.pack(fill="x", padx=24, pady=(0, 16))
        controls.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(
            controls,
            text="Balsa",
            text_color=TEXT,
            font=ctk.CTkFont(size=15, weight="bold"),
        ).grid(row=0, column=0, padx=(18, 12), pady=16, sticky="w")
        balsa_combo = ctk.CTkComboBox(
            controls,
            values=self.balsas,
            variable=self.balsa_var,
            command=lambda _value: self.on_balsa_change(),
            fg_color=SURFACE_2,
            border_color=BORDER,
            button_color=ACCENT_DEEP,
            button_hover_color=ACCENT_HOVER,
            dropdown_fg_color=SURFACE,
            dropdown_hover_color=SURFACE_3,
            dropdown_text_color=TEXT,
            text_color=TEXT,
            width=230,
            height=38,
            corner_radius=4,
            font=ctk.CTkFont(size=13, weight="bold"),
            dropdown_font=ctk.CTkFont(size=13),
            state="readonly",
        )
        balsa_combo.grid(row=0, column=1, padx=(0, 16), pady=16, sticky="w")
        actions = ctk.CTkFrame(controls, fg_color="transparent")
        actions.grid(row=0, column=2, padx=(0, 16), pady=16, sticky="e")
        ctk.CTkButton(
            actions,
            text="Generar INSERT",
            command=self.generate_sql,
            fg_color=ACCENT_DEEP,
            hover_color=ACCENT_HOVER,
            corner_radius=4,
            height=38,
            font=ctk.CTkFont(size=13, weight="bold"),
        ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            actions,
            text="Ver mapa",
            command=self.open_map,
            fg_color=SURFACE_3,
            hover_color=BORDER,
            corner_radius=4,
            height=38,
            font=ctk.CTkFont(size=13, weight="bold"),
        ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            actions,
            text="Generar todas",
            command=self.generate_all_txt,
            fg_color=SURFACE_3,
            hover_color=BORDER,
            corner_radius=4,
            height=38,
            font=ctk.CTkFont(size=13, weight="bold"),
        ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            actions,
            text="Copiar SQL",
            command=self.copy_sql,
            fg_color=SUCCESS,
            hover_color="#0d9488",
            text_color="#042f2e",
            corner_radius=4,
            height=38,
            font=ctk.CTkFont(size=13, weight="bold"),
        ).pack(side="left")
        ctk.CTkButton(
            actions,
            text="Actualizar",
            command=self.open_update_window,
            fg_color=SURFACE_3,
            hover_color=BORDER,
            corner_radius=4,
            height=38,
            font=ctk.CTkFont(size=13, weight="bold"),
        ).pack(side="left", padx=(8, 0))

        status_row = ctk.CTkFrame(self, fg_color="transparent")
        status_row.pack(fill="x", padx=24, pady=(0, 12))
        self.metric_card(status_row, "Nodos filtrados", self.nodos_count_var).pack(side="left", fill="x", expand=True, padx=(0, 12))
        self.metric_card(status_row, "Conducciones filtradas", self.conducciones_count_var).pack(side="left", fill="x", expand=True, padx=(0, 12))
        self.metric_card(status_row, "Balsas disponibles", self.balsa_count_var).pack(side="left", fill="x", expand=True, padx=(0, 12))
        ctk.CTkLabel(
            status_row,
            textvariable=self.status_var,
            fg_color=SURFACE,
            text_color=TEXT_SOFT,
            corner_radius=5,
            width=150,
            font=ctk.CTkFont(size=12, weight="bold"),
        ).pack(side="left", fill="y")

        main = ctk.CTkFrame(self, fg_color="transparent")
        main.pack(fill="both", expand=True, padx=24, pady=(0, 20))
        main.grid_columnconfigure(0, weight=3, uniform="content")
        main.grid_columnconfigure(1, weight=2, uniform="content")
        main.grid_rowconfigure(0, weight=1)

        tabview = ctk.CTkTabview(
            main,
            fg_color=SURFACE,
            segmented_button_fg_color=SURFACE_2,
            segmented_button_selected_color=ACCENT_DEEP,
            segmented_button_selected_hover_color=ACCENT_HOVER,
            segmented_button_unselected_color=SURFACE_2,
            segmented_button_unselected_hover_color=SURFACE_3,
            text_color=TEXT,
            corner_radius=5,
            border_width=1,
            border_color=BORDER,
        )
        tabview.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        tabview.add(f"Nodos ({len(self.nodos.features)})")
        tabview.add(f"Conducciones ({len(self.conducciones.features)})")
        self.nodos_table = ScrollableTree(tabview.tab(f"Nodos ({len(self.nodos.features)})"), [*self.nodos.fields, "geometrygood"])
        self.conducciones_table = ScrollableTree(
            tabview.tab(f"Conducciones ({len(self.conducciones.features)})"),
            [*self.conducciones.fields, "geometrygood"],
        )
        self.nodos_table.pack(fill="both", expand=True, padx=8, pady=8)
        self.conducciones_table.pack(fill="both", expand=True, padx=8, pady=8)

        sql_area = ctk.CTkFrame(main, fg_color="transparent")
        sql_area.grid(row=0, column=1, sticky="nsew")
        sql_area.grid_columnconfigure(0, weight=1)
        sql_area.grid_rowconfigure(0, weight=1, uniform="sql")
        sql_area.grid_rowconfigure(1, weight=1, uniform="sql")
        self.nodos_sql_text = self.create_insert_panel(
            sql_area,
            key="nodos",
            title="INSERT nodos - ge_puntos_red",
            hint="Nodos filtrados por balsa y base de datos destino.",
            row=0,
            pady=(0, 12),
        )
        self.conducciones_sql_text = self.create_insert_panel(
            sql_area,
            key="conducciones",
            title="INSERT conducciones - ge_conducciones",
            hint="NODO_INI -> idPuntoIn, NODO_FIN -> idPuntoOut.",
            row=1,
            pady=(0, 0),
        )

    def metric_card(self, parent: tk.Widget, label: str, value_var: tk.StringVar) -> ctk.CTkFrame:
        frame = ctk.CTkFrame(parent, fg_color=SURFACE_2, corner_radius=5, border_width=1, border_color="#17395c")
        ctk.CTkLabel(
            frame,
            text=label.upper(),
            text_color=TEXT_SOFT,
            font=ctk.CTkFont(size=11, weight="bold"),
        ).pack(anchor="w", padx=16, pady=(12, 0))
        ctk.CTkLabel(
            frame,
            textvariable=value_var,
            text_color=TEXT,
            font=ctk.CTkFont(size=26, weight="bold"),
        ).pack(anchor="w", padx=16, pady=(2, 12))
        return frame

    def create_insert_panel(
        self,
        parent: tk.Widget,
        key: str,
        title: str,
        hint: str,
        row: int,
        pady: tuple[int, int],
    ) -> ctk.CTkTextbox:
        panel = ctk.CTkFrame(parent, fg_color=SURFACE, corner_radius=5, border_width=1, border_color=BORDER)
        panel.grid(row=row, column=0, sticky="nsew", pady=pady)
        panel.grid_rowconfigure(1, weight=1)
        panel.grid_columnconfigure(0, weight=1)

        header = ctk.CTkFrame(panel, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 8))
        header.grid_columnconfigure(0, weight=1)
        title_block = ctk.CTkFrame(header, fg_color="transparent")
        title_block.grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(
            title_block,
            text=title,
            text_color=TEXT,
            font=ctk.CTkFont(size=15, weight="bold"),
        ).pack(anchor="w")
        ctk.CTkLabel(
            title_block,
            text=hint,
            text_color=TEXT_SOFT,
            font=ctk.CTkFont(size=12),
        ).pack(anchor="w")
        toggle_button = ctk.CTkButton(
            header,
            text="Expandir",
            command=lambda panel_key=key: self.open_expanded_sql_window(panel_key),
            fg_color=SURFACE_3,
            hover_color=BORDER,
            corner_radius=4,
            width=94,
            height=32,
            font=ctk.CTkFont(size=12, weight="bold"),
        )
        toggle_button.grid(row=0, column=1, sticky="e", padx=(12, 0))

        textbox = ctk.CTkTextbox(
            panel,
            wrap="none",
            font=ctk.CTkFont(family="Menlo", size=12),
            fg_color="#03101f",
            text_color="#dbeafe",
            scrollbar_button_color=SURFACE_3,
            scrollbar_button_hover_color=BORDER,
            corner_radius=4,
            border_width=1,
            border_color="#123453",
        )
        textbox.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 14))

        self.sql_panels[key] = panel
        self.sql_toggle_buttons[key] = toggle_button
        self.sql_panel_rows[key] = row
        self.sql_textboxes[key] = textbox
        self.sql_panel_titles[key] = title
        return textbox

    def open_expanded_sql_window(self, key: str) -> None:
        source_textbox = self.sql_textboxes[key]
        sql = source_textbox.get("1.0", "end-1c")
        title = self.sql_panel_titles[key]

        window = ctk.CTkToplevel(self)
        window.title(title)
        window.configure(fg_color=BG)
        screen_width = window.winfo_screenwidth()
        screen_height = window.winfo_screenheight()
        width = int(screen_width * 0.92)
        height = int(screen_height * 0.88)
        x = max((screen_width - width) // 2, 0)
        y = max((screen_height - height) // 2, 0)
        window.geometry(f"{width}x{height}+{x}+{y}")
        window.minsize(900, 620)
        window.grid_columnconfigure(0, weight=1)
        window.grid_rowconfigure(1, weight=1)

        header = ctk.CTkFrame(window, fg_color=SURFACE, corner_radius=5, border_width=1, border_color=BORDER)
        header.grid(row=0, column=0, sticky="ew", padx=18, pady=(18, 12))
        header.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(
            header,
            text=title,
            text_color=TEXT,
            font=ctk.CTkFont(size=18, weight="bold"),
        ).grid(row=0, column=0, sticky="w", padx=16, pady=12)
        ctk.CTkButton(
            header,
            text="Copiar",
            command=lambda content=sql: self.copy_text_to_clipboard(content),
            fg_color=SUCCESS,
            hover_color="#0d9488",
            text_color="#042f2e",
            corner_radius=4,
            width=90,
            height=34,
            font=ctk.CTkFont(size=12, weight="bold"),
        ).grid(row=0, column=1, sticky="e", padx=(0, 8), pady=12)
        ctk.CTkButton(
            header,
            text="Cerrar",
            command=window.destroy,
            fg_color=SURFACE_3,
            hover_color=BORDER,
            corner_radius=4,
            width=90,
            height=34,
            font=ctk.CTkFont(size=12, weight="bold"),
        ).grid(row=0, column=2, sticky="e", padx=(0, 16), pady=12)

        expanded_text = ctk.CTkTextbox(
            window,
            wrap="none",
            font=ctk.CTkFont(family="Menlo", size=13),
            fg_color="#03101f",
            text_color="#dbeafe",
            scrollbar_button_color=SURFACE_3,
            scrollbar_button_hover_color=BORDER,
            corner_radius=4,
            border_width=1,
            border_color="#123453",
        )
        expanded_text.grid(row=1, column=0, sticky="nsew", padx=18, pady=(0, 18))
        expanded_text.insert("1.0", sql)
        expanded_text.focus_set()
        window.lift()

    def copy_text_to_clipboard(self, text: str) -> None:
        self.clipboard_clear()
        self.clipboard_append(text)
        self.status_var.set("SQL copiado al portapapeles")

    def current_features(self) -> tuple[list[Feature], list[Feature]]:
        balsa = self.balsa_var.get()
        return self.features_for_balsa(balsa)

    def features_for_balsa(self, balsa: str) -> tuple[list[Feature], list[Feature]]:
        nodos = [feature for feature in self.nodos.features if matches_balsa(feature, balsa)]
        conducciones = [feature for feature in self.conducciones.features if matches_balsa(feature, balsa)]
        return nodos, conducciones

    def refresh_tables(self) -> None:
        nodos, conducciones = self.current_features()
        self.nodos_table.load_features(nodos, [*self.nodos.fields, "geometrygood"])
        self.conducciones_table.load_features(conducciones, [*self.conducciones.fields, "geometrygood"])
        self.nodos_count_var.set(f"{len(nodos):,}".replace(",", "."))
        self.conducciones_count_var.set(f"{len(conducciones):,}".replace(",", "."))
        self.status_var.set(f"{self.balsa_var.get()} activa")

    def on_balsa_change(self) -> None:
        self.refresh_tables()
        self.generate_sql()

    def build_sql_blocks(self, selected_label: str, balsas_to_emit: list[str]) -> tuple[str, str]:
        nodos_lines = [
            f"-- Balsa seleccionada: {selected_label}",
            "-- INSERTS para ge_puntos_red. Cada sentencia incluye base_de_datos.tabla.",
            "",
        ]
        conducciones_lines = [
            f"-- Balsa seleccionada: {selected_label}",
            "-- INSERTS para ge_conducciones. Cada sentencia incluye base_de_datos.tabla.",
            "-- Relación conducción-nodo tomada de conduc_nodos: NODO_INI -> idPuntoIn, NODO_FIN -> idPuntoOut.",
            "",
        ]
        for block_balsa in balsas_to_emit:
            nodos, conducciones = self.features_for_balsa(block_balsa)
            database = database_for_balsa(block_balsa)
            nodos_lines.extend(
                [
                    f"-- {block_balsa}: {balsa_detail(block_balsa)}",
                    f"-- Base de datos: {database}",
                    f"-- Nodos: {len(nodos)}",
                    "",
                ]
            )
            for feature in nodos:
                nodos_lines.append(nodo_insert(feature, database))
            nodos_lines.append("")

            conducciones_lines.extend(
                [
                    f"-- {block_balsa}: {balsa_detail(block_balsa)}",
                    f"-- Base de datos: {database}",
                    f"-- Conducciones: {len(conducciones)}",
                    "",
                ]
            )
            for idx, feature in enumerate(conducciones, start=1):
                conducciones_lines.append(conduccion_insert(feature, idx, database))
            conducciones_lines.append("")

        return "\n".join(nodos_lines).rstrip(), "\n".join(conducciones_lines).rstrip()

    def generate_sql(self) -> None:
        self.nodos_sql_text.delete("1.0", "end")
        self.conducciones_sql_text.delete("1.0", "end")
        self.nodos_sql_text.update_idletasks()
        self.conducciones_sql_text.update_idletasks()

        balsa = self.balsa_var.get()
        balsas_to_emit = list(BALSAS_TO_SECTORS) if balsa == ALL_BALSAS else [balsa]
        nodos_sql, conducciones_sql = self.build_sql_blocks(balsa, balsas_to_emit)
        self.nodos_sql_text.insert("1.0", nodos_sql)
        self.conducciones_sql_text.insert("1.0", conducciones_sql)

    def generate_all_txt(self) -> None:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_dir = APP_DIR / f"inserts_generados_{timestamp}"
        output_dir.mkdir(parents=True, exist_ok=False)

        written_files: list[Path] = []
        for index, balsa in enumerate(BALSAS_TO_SECTORS, start=1):
            nodos_sql, conducciones_sql = self.build_sql_blocks(balsa, [balsa])
            nodos_path = output_dir / f"balsa_{index}_nodos.txt"
            conducciones_path = output_dir / f"balsa_{index}_conducciones.txt"
            nodos_path.write_text(nodos_sql + "\n", encoding="utf-8")
            conducciones_path.write_text(conducciones_sql + "\n", encoding="utf-8")
            written_files.extend([nodos_path, conducciones_path])

        self.status_var.set(f"Generados {len(written_files)} TXT")
        messagebox.showinfo(
            "Generar todas",
            f"Se han generado {len(written_files)} archivos TXT en:\n{output_dir}",
        )

    def copy_sql(self) -> None:
        sql = "\n\n".join(
            [
                self.nodos_sql_text.get("1.0", "end-1c"),
                self.conducciones_sql_text.get("1.0", "end-1c"),
            ]
        ).strip()
        self.clipboard_clear()
        self.clipboard_append(sql)
        self.status_var.set("SQL copiado al portapapeles")

    def open_map(self) -> None:
        nodos, conducciones = self.current_features()
        if not nodos and not conducciones:
            messagebox.showinfo("Mapa", "No hay datos para la balsa seleccionada.")
            return
        MapWindow(self, nodos, conducciones, self.balsa_var.get())

    def open_update_window(self) -> None:
        UpdateWindow(self)


if __name__ == "__main__":
    App().mainloop()
