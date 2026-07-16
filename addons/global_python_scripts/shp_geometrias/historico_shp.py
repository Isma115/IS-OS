#!/usr/bin/env python3
"""Importador SQL de historico de parcelas desde shapefile."""

from __future__ import annotations

import json
import os
import re
import tempfile
import tkinter as tk
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

try:
    import pymysql
except ImportError:  # pragma: no cover
    pymysql = None

try:
    import shapefile
except ImportError:
    raise SystemExit("Falta pyshp. Instala con: python3 -m pip install pyshp")

try:
    from dotenv import dotenv_values
except ImportError:  # pragma: no cover
    dotenv_values = None

from pyproj import CRS, Transformer
from shapely.geometry import MultiPolygon, Polygon
from shapely.geometry import shape as shapely_shape
from shapely.ops import transform as shapely_transform
from shapely.ops import unary_union
from shapely.wkt import dumps as wkt_dumps
from shapely.wkt import loads as wkt_loads


TARGET_TABLE = "ge_parcelas_historico"
PARENT_TABLE = "ge_parcelas"
IDENTIFIER_RE = re.compile(r"^[A-Za-z0-9_]+$")
DB_NAME_RE = re.compile(r"^hidrasmart_is_b[0-9]+$", re.IGNORECASE)
TRUTHY = {"1", "true", "yes", "y", "on", "si", "s"}
NO_SOURCE = "-- Sin mapear --"
BATCH_OPTIONS = (
    "Completo",
    "Lotes de 250",
    "Lotes de 500",
    "Lotes de 750",
    "Lotes de 1000",
    "Lotes de 2500",
    "Lotes de 5000",
)


@dataclass(frozen=True)
class ColumnInfo:
    name: str
    data_type: str
    column_type: str
    nullable: bool
    key: str
    default: Any
    extra: str


def project_root() -> Path:
    path = Path(__file__).resolve()
    for parent in path.parents:
        if (parent / "config.json").is_file() and (parent / "PyScripts").is_dir():
            return parent
    return path.parents[3]


def find_env_path() -> Path:
    candidates = [
        os.environ.get("HIDRASMART_ENV_PATH"),
        os.environ.get("HIDRASMART_GLOBAL_ENV"),
        str(project_root() / ".env"),
        str(Path.cwd() / ".env"),
    ]
    for raw_path in candidates:
        if not raw_path:
            continue
        path = Path(raw_path).expanduser()
        if path.is_file():
            return path.resolve()
    raise FileNotFoundError("No se encontro el .env del proyecto.")


def fallback_dotenv_values(path: Path) -> dict[str, str]:
    env: dict[str, str] = {}
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        env[key.strip()] = value.strip().strip('"').strip("'")
    return env


def load_env(path: Path) -> dict[str, Any]:
    env = dict(dotenv_values(path)) if dotenv_values else fallback_dotenv_values(path)
    host = str(env.get("AZURE_MYSQL_HOST") or "").strip()
    user = str(env.get("AZURE_MYSQL_USER") or env.get("USUARIO") or "").strip()
    password = str(env.get("AZURE_MYSQL_PASSWORD") or env.get("CLAVE") or "").strip()
    if not host or not user or not password:
        raise ValueError(
            "Faltan variables en .env. Requiere AZURE_MYSQL_HOST y "
            "AZURE_MYSQL_USER/AZURE_MYSQL_PASSWORD o USUARIO/CLAVE."
        )
    env["_MYSQL_HOST"] = host
    env["_MYSQL_USER"] = user
    env["_MYSQL_PASSWORD"] = password
    return env


def build_ssl_config(env: dict[str, Any]) -> tuple[dict[str, Any] | None, str | None]:
    ssl_enabled = str(env.get("AZURE_MYSQL_SSL") or "").strip().lower() in TRUTHY
    if not ssl_enabled:
        return None, None

    pem_value = str(env.get("PEM_CERTIFICATE_DDBB") or "").strip()
    if not pem_value:
        return {}, None
    if "BEGIN CERTIFICATE" in pem_value or "\\n" in pem_value:
        fd, temp_path = tempfile.mkstemp(suffix=".pem", prefix="mysql_ca_")
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            handle.write(pem_value.replace("\\n", "\n"))
        return {"ca": temp_path}, temp_path
    return {"ca": pem_value}, None


def connect_mysql(database: str | None = None) -> tuple[Any, str | None, Path]:
    if pymysql is None:
        raise RuntimeError("Falta pymysql. Instala con: python3 -m pip install pymysql")
    env_path = find_env_path()
    env = load_env(env_path)
    ssl_config, temp_pem = build_ssl_config(env)
    kwargs: dict[str, Any] = {
        "host": env["_MYSQL_HOST"],
        "port": int(env.get("AZURE_MYSQL_PORT", 3306)),
        "user": env["_MYSQL_USER"],
        "password": env["_MYSQL_PASSWORD"],
        "charset": "utf8mb4",
        "cursorclass": pymysql.cursors.DictCursor,
        "ssl": ssl_config,
        "connect_timeout": int(env.get("MYSQL_CONNECT_TIMEOUT") or 10),
        "read_timeout": int(env.get("MYSQL_READ_TIMEOUT") or 600),
        "write_timeout": int(env.get("MYSQL_WRITE_TIMEOUT") or 600),
    }
    if database:
        kwargs["database"] = database
    return pymysql.connect(**kwargs), temp_pem, env_path


def cleanup_temp_pem(temp_pem: str | None) -> None:
    if temp_pem:
        try:
            Path(temp_pem).unlink(missing_ok=True)
        except OSError:
            pass


def validate_identifier(value: str, label: str) -> str:
    if not IDENTIFIER_RE.fullmatch(value):
        raise ValueError(f"{label} invalido para SQL: {value!r}")
    return value


def q_ident(value: str) -> str:
    validate_identifier(value, "Identificador")
    return f"`{value}`"


def q_table(schema: str, table: str) -> str:
    return f"{q_ident(schema)}.{q_ident(table)}"


def fetch_available_databases() -> list[str]:
    conn, temp_pem, _env_path = connect_mysql()
    try:
        with conn.cursor() as cur:
            cur.execute("SHOW DATABASES LIKE 'hidrasmart_is_b%'")
            rows = cur.fetchall()
    finally:
        conn.close()
        cleanup_temp_pem(temp_pem)

    databases: list[str] = []
    for row in rows:
        value = str(next(iter(row.values())) or "")
        if DB_NAME_RE.fullmatch(value):
            databases.append(value)
    return sorted(databases)


def fetch_columns(database: str, table: str) -> list[ColumnInfo]:
    validate_identifier(database, "Base de datos")
    validate_identifier(table, "Tabla")
    conn, temp_pem, _env_path = connect_mysql()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT COLUMN_NAME, DATA_TYPE, COLUMN_TYPE, IS_NULLABLE,
                       COLUMN_KEY, COLUMN_DEFAULT, EXTRA
                FROM information_schema.COLUMNS
                WHERE TABLE_SCHEMA = %s AND TABLE_NAME = %s
                ORDER BY ORDINAL_POSITION
                """,
                (database, table),
            )
            rows = cur.fetchall()
    finally:
        conn.close()
        cleanup_temp_pem(temp_pem)

    return [
        ColumnInfo(
            name=str(row["COLUMN_NAME"]),
            data_type=str(row["DATA_TYPE"] or "").lower(),
            column_type=str(row["COLUMN_TYPE"] or "").lower(),
            nullable=str(row["IS_NULLABLE"]).upper() == "YES",
            key=str(row["COLUMN_KEY"] or ""),
            default=row["COLUMN_DEFAULT"],
            extra=str(row["EXTRA"] or "").lower(),
        )
        for row in rows
    ]


def encoding_candidates(shp_path: Path) -> list[str]:
    candidates = ["utf-8"]
    cpg = shp_path.with_suffix(".cpg")
    if cpg.is_file():
        text = cpg.read_text(encoding="utf-8", errors="replace").strip()
        if text and text.lower() != "utf-8":
            candidates.append(text)
    candidates.extend(["cp1252", "latin1"])

    result: list[str] = []
    seen: set[str] = set()
    for encoding in candidates:
        key = encoding.lower()
        if key in seen:
            continue
        seen.add(key)
        result.append(encoding)
    return result


def load_shapefile_data(shp_path: Path, encoding: str) -> tuple[list[str], list[list[str]], list[Any]]:
    with shapefile.Reader(str(shp_path), encoding=encoding) as reader:
        fields = [field[0] for field in reader.fields[1:]]
        rows: list[list[str]] = []
        shapes: list[Any] = []
        for shape_record in reader.iterShapeRecords():
            rows.append([str(value) if value is not None else "" for value in shape_record.record])
            shapes.append(shape_record.shape)
    return fields, rows, shapes


def load_shapefile_data_auto(shp_path: Path) -> tuple[str, list[str], list[list[str]], list[Any]]:
    last_error: UnicodeDecodeError | None = None
    for encoding in encoding_candidates(shp_path):
        try:
            fields, rows, shapes = load_shapefile_data(shp_path, encoding)
            return encoding, fields, rows, shapes
        except UnicodeDecodeError as exc:
            last_error = exc
            continue
    if last_error is not None:
        raise last_error
    raise UnicodeDecodeError("shapefile", b"", 0, 1, "no se pudo detectar encoding")


def build_transformer(shp_path: Path) -> Any:
    prj_path = shp_path.with_suffix(".PRJ")
    if not prj_path.exists():
        prj_path = shp_path.with_suffix(".prj")
    if not prj_path.exists():
        raise FileNotFoundError(f"No existe el archivo de proyeccion: {prj_path}")
    source_crs = CRS.from_wkt(prj_path.read_text(encoding="utf-8"))
    return Transformer.from_crs(source_crs, CRS.from_epsg(4326), always_xy=True).transform


def force_multipolygon(geometry: Any) -> MultiPolygon:
    if geometry is None or geometry.is_empty:
        raise ValueError("Geometria vacia")
    if isinstance(geometry, MultiPolygon):
        return geometry
    if isinstance(geometry, Polygon):
        return MultiPolygon([geometry])
    polygons = [item for item in getattr(geometry, "geoms", []) if isinstance(item, Polygon)]
    if polygons:
        return MultiPolygon(polygons)
    raise ValueError(f"Geometria no poligonal: {geometry.geom_type}")


def shape_to_geometry(shape_object: Any, transformer: Any) -> MultiPolygon:
    geometry = shapely_shape(shape_object.__geo_interface__)
    geometry_4326 = shapely_transform(transformer, geometry)
    multipolygon = force_multipolygon(geometry_4326)
    if not multipolygon.is_valid:
        multipolygon = force_multipolygon(multipolygon.buffer(0))
    return multipolygon


def shape_to_wkt(shape_object: Any, transformer: Any) -> str:
    return wkt_dumps(shape_to_geometry(shape_object, transformer), rounding_precision=15, trim=True)


def sql_string(value: Any) -> str:
    return "'" + str(value).replace("\\", "\\\\").replace("'", "''") + "'"


def clean_cell(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if text.lower() in {"none", "null", "nan"}:
        return ""
    return text


def sql_nullable_string(value: Any) -> str:
    text = clean_cell(value)
    return sql_string(text) if text else "NULL"


def sql_number(value: Any) -> str:
    text = clean_cell(value).replace(",", ".")
    if not text:
        return "NULL"
    try:
        number = float(text)
    except ValueError:
        return "NULL"
    return str(int(number)) if number.is_integer() else str(number)


def sql_bool(value: Any) -> str:
    text = clean_cell(value).lower()
    if not text:
        return "NULL"
    if text in TRUTHY:
        return "1"
    if text in {"0", "false", "no", "n", "off"}:
        return "0"
    return sql_number(text)


def parse_date(value: Any) -> str:
    text = clean_cell(value)
    if not text:
        return ""
    if re.fullmatch(r"\d{8}", text):
        try:
            return datetime.strptime(text, "%Y%m%d").date().isoformat()
        except ValueError:
            pass
    text = text.replace("T", " ").split(" ")[0]
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%m/%d/%Y"):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            continue
    return ""


def sql_date(value: Any) -> str:
    parsed = parse_date(value)
    return sql_string(parsed) if parsed else "NULL"


def sql_geometry(wkt: str) -> str:
    return f"ST_GeomFromText({sql_string(wkt)}, 4326)"


def sql_value_for_column(value: Any, column: ColumnInfo) -> str:
    if column.data_type in {"int", "bigint", "smallint", "mediumint", "decimal", "double", "float"}:
        return sql_number(value)
    if column.data_type in {"tinyint", "bit", "bool", "boolean"}:
        return sql_bool(value)
    if column.data_type == "date":
        return sql_date(value)
    if column.data_type in {"datetime", "timestamp"}:
        parsed = parse_date(value)
        return sql_string(f"{parsed} 00:00:00") if parsed else "NULL"
    return sql_nullable_string(value)


def compare_value_for_column(value: Any, column: ColumnInfo) -> str:
    if value is None:
        return ""
    if column.data_type in {"int", "bigint", "smallint", "mediumint", "decimal", "double", "float"}:
        normalized = sql_number(value)
        return "" if normalized == "NULL" else normalized
    if column.data_type in {"tinyint", "bit", "bool", "boolean"}:
        normalized = sql_bool(value)
        return "" if normalized == "NULL" else normalized
    if column.data_type in {"date", "datetime", "timestamp"}:
        return parse_date(value)
    return clean_cell(value)


def format_value(value: Any, limit: int = 160) -> str:
    if value is None:
        return ""
    if isinstance(value, bytes):
        text = value.hex()
    else:
        text = str(value)
    text = text.replace("\n", "\\n")
    return text if len(text) <= limit else text[: limit - 3] + "..."


def normalize_name(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", value.lower())


def default_source_for_column(column: str, fields: list[str]) -> str:
    if not fields:
        return ""
    aliases: dict[str, tuple[str, ...]] = {
        "refCat": ("refcat", "ref_cat", "referencia", "rc"),
        "dimension": ("dimension", "area", "shape_area", "superficie", "sup"),
        "provisional": ("provisional", "prov"),
        "fechaAlta": ("fechaalta", "fecha_alta", "fecalta", "alta"),
        "fechaBaja": ("fechabaja", "fecha_baja", "fecbaja", "baja"),
        "idPropietario": ("idpropietario", "id_propietario", "propietario", "titular"),
        "poligono": ("poligono", "pol", "masa"),
        "parcela": ("parcela", "parc"),
        "paraje": ("paraje", "nombre"),
        "sector": ("sector", "balsa", "zona"),
        "terminoMunicipal": ("terminomunicipal", "municipio", "termino", "tm"),
    }
    normalized_fields = {normalize_name(field): field for field in fields}
    for candidate in (column, *aliases.get(column, ())):
        found = normalized_fields.get(normalize_name(candidate))
        if found:
            return found
    return ""


def disable_combobox_mousewheel(combo: ttk.Combobox) -> ttk.Combobox:
    def block_mousewheel(_event: tk.Event) -> str:
        return "break"

    combo.bind("<MouseWheel>", block_mousewheel)
    combo.bind("<Button-4>", block_mousewheel)
    combo.bind("<Button-5>", block_mousewheel)
    return combo


def bind_mousewheel_to_canvas(widget: tk.Widget, canvas: tk.Canvas) -> None:
    def scroll_canvas(event: tk.Event) -> str:
        event_num = getattr(event, "num", None)
        if event_num == 4:
            units = -1
        elif event_num == 5:
            units = 1
        else:
            units = -1 if getattr(event, "delta", 0) > 0 else 1
        canvas.yview_scroll(units, "units")
        return "break"

    widget.bind("<MouseWheel>", scroll_canvas)
    widget.bind("<Button-4>", scroll_canvas)
    widget.bind("<Button-5>", scroll_canvas)


class HistoricoShpWindow:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Historico SHP")
        self.root.geometry("1220x880")
        self.root.minsize(940, 680)

        self.shp_var = tk.StringVar()
        self.database_var = tk.StringVar(value="hidrasmart_is_b1")
        self.table_var = tk.StringVar(value=TARGET_TABLE)
        self.insert_ignore_var = tk.BooleanVar(value=False)
        self.include_geometry_var = tk.BooleanVar(value=True)
        self.generate_updates_var = tk.BooleanVar(value=False)
        self.batch_mode_var = tk.StringVar(value=BATCH_OPTIONS[0])
        self.mapping_var = tk.StringVar()
        self.status_var = tk.StringVar(value="")
        self.schema_status_var = tk.StringVar(value="")

        self.fields: list[str] = []
        self.rows: list[list[str]] = []
        self.shapes: list[Any] = []
        self.target_columns: list[ColumnInfo] = []
        self.parent_columns: list[ColumnInfo] = []
        self.column_mappings: list[tuple[str, str, bool]] = []
        self._syncing_mapping_var = False

        self.mapping_var.trace_add("write", self._on_mapping_var_changed)
        self.database_var.trace_add("write", self._on_database_changed)

        self._build_ui()
        self.root.after_idle(self.refresh_databases)

    def _build_ui(self) -> None:
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(1, weight=1)
        self.root.rowconfigure(3, weight=1)

        form = ttk.Frame(self.root, padding=12)
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="SHP historico").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(form, textvariable=self.shp_var).grid(row=0, column=1, sticky="ew", padx=(8, 8), pady=4)
        ttk.Button(form, text="Buscar...", command=self.select_shp).grid(row=0, column=2, sticky="ew", pady=4)
        ttk.Button(form, text="Cargar SHP", command=self.load_shp).grid(row=0, column=3, sticky="ew", pady=4)

        ttk.Label(form, text="BBDD").grid(row=1, column=0, sticky="w", pady=4)
        self.database_combo = ttk.Combobox(form, textvariable=self.database_var, state="readonly", width=26)
        disable_combobox_mousewheel(self.database_combo)
        self.database_combo.grid(row=1, column=1, sticky="w", padx=(8, 8), pady=4)
        ttk.Button(form, text="Conectar", command=self.load_db_metadata).grid(row=1, column=2, sticky="ew", pady=4)
        ttk.Label(form, text=f"Tabla destino: {TARGET_TABLE}").grid(row=1, column=3, sticky="w", pady=4)

        relation = (
            f"Relacion funcional: {TARGET_TABLE}.refCat -> {PARENT_TABLE}.refCat "
            "(sin FK declarada en la BBDD)."
        )
        ttk.Label(form, text=relation).grid(row=2, column=0, columnspan=4, sticky="w", pady=(2, 0))
        ttk.Label(form, textvariable=self.schema_status_var).grid(row=3, column=0, columnspan=4, sticky="w", pady=(2, 0))

        table_frame = ttk.Frame(self.root, padding=(12, 0, 12, 4))
        table_frame.grid(row=1, column=0, sticky="nsew")
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(table_frame, show="headings")
        y_scroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        x_scroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.tree.bind("<Double-1>", self._on_tree_double_click)
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")

        actions = ttk.Frame(self.root, padding=(12, 4, 12, 4))
        actions.grid(row=2, column=0, sticky="ew")
        actions.columnconfigure(10, weight=1)
        ttk.Button(actions, text="Mapeo", command=self.open_mapping_modal).grid(row=0, column=0, sticky="w")
        ttk.Button(actions, text="Validar refCat", command=self.validate_refcats).grid(row=0, column=1, sticky="w", padx=(8, 0))
        ttk.Button(actions, text="Ver seleccionado", command=self.compare_selected_record).grid(row=0, column=2, sticky="w", padx=(8, 0))
        ttk.Button(actions, text="Generar INSERTs", command=self.generate_inserts).grid(row=0, column=3, sticky="w", padx=(8, 0))
        ttk.Checkbutton(actions, text="INSERT IGNORE", variable=self.insert_ignore_var).grid(row=0, column=4, sticky="w", padx=(16, 0))
        ttk.Checkbutton(actions, text="geometrygood", variable=self.include_geometry_var).grid(row=0, column=5, sticky="w", padx=(8, 0))
        ttk.Checkbutton(actions, text="Generar UPDATES", variable=self.generate_updates_var).grid(row=0, column=6, sticky="w", padx=(8, 0))
        ttk.Label(actions, text="Salida").grid(row=0, column=7, sticky="w", padx=(16, 4))
        self.batch_combo = ttk.Combobox(
            actions,
            textvariable=self.batch_mode_var,
            values=BATCH_OPTIONS,
            state="readonly",
            width=15,
        )
        disable_combobox_mousewheel(self.batch_combo)
        self.batch_combo.grid(row=0, column=8, sticky="w")

        results_frame = ttk.Frame(self.root, padding=(12, 0, 12, 4))
        results_frame.grid(row=3, column=0, sticky="nsew")
        results_frame.columnconfigure(0, weight=1)
        results_frame.rowconfigure(0, weight=1)

        self.result_tree = ttk.Treeview(results_frame, show="headings")
        result_y = ttk.Scrollbar(results_frame, orient="vertical", command=self.result_tree.yview)
        result_x = ttk.Scrollbar(results_frame, orient="horizontal", command=self.result_tree.xview)
        self.result_tree.configure(yscrollcommand=result_y.set, xscrollcommand=result_x.set)
        self.result_tree.grid(row=0, column=0, sticky="nsew")
        result_y.grid(row=0, column=1, sticky="ns")
        result_x.grid(row=1, column=0, sticky="ew")

        ttk.Label(self.root, textvariable=self.status_var, anchor="w", padding=(12, 4)).grid(
            row=4, column=0, sticky="ew"
        )

    def _on_database_changed(self, *_args: object) -> None:
        self.target_columns = []
        self.parent_columns = []
        self.schema_status_var.set("")

    def refresh_databases(self) -> None:
        try:
            databases = fetch_available_databases()
        except Exception as exc:
            self.status_var.set(f"No se pudieron cargar BBDD: {exc}")
            return
        self.database_combo["values"] = databases
        current = self.database_var.get().strip()
        if current not in databases and databases:
            self.database_var.set(databases[0])
        self.status_var.set(f"BBDD disponibles: {len(databases)}")

    def load_db_metadata(self) -> None:
        database = self.database_var.get().strip()
        if not database:
            messagebox.showwarning("Sin BBDD", "Selecciona una base de datos.")
            return
        try:
            self.target_columns = fetch_columns(database, TARGET_TABLE)
            self.parent_columns = fetch_columns(database, PARENT_TABLE)
            if not self.target_columns:
                raise ValueError(f"No existe {database}.{TARGET_TABLE} o no tiene columnas.")
            if not self.parent_columns:
                raise ValueError(f"No existe {database}.{PARENT_TABLE} o no tiene columnas.")
            self._build_column_mapping()
        except Exception as exc:
            messagebox.showerror("Error BBDD", str(exc))
            return

        target_names = ", ".join(column.name for column in self.target_columns)
        self.schema_status_var.set(
            f"{database}.{TARGET_TABLE}: {len(self.target_columns)} columnas. "
            f"{database}.{PARENT_TABLE}: {len(self.parent_columns)} columnas."
        )
        self.status_var.set(f"Columnas destino: {target_names}")

    def select_shp(self) -> None:
        current = Path(self.shp_var.get()).expanduser() if self.shp_var.get() else Path.cwd()
        initial_dir = current.parent if current.is_file() else current
        selected = filedialog.askopenfilename(
            title="Selecciona shapefile historico",
            initialdir=str(initial_dir if initial_dir.exists() else Path.cwd()),
            filetypes=(("Shapefile", "*.shp *.SHP"), ("Todos", "*.*")),
        )
        if selected:
            self.shp_var.set(selected)
            self.load_shp()

    def load_shp(self) -> None:
        shp_path = Path(self.shp_var.get()).expanduser()
        if not shp_path.is_file():
            messagebox.showwarning("Sin fichero", "Selecciona un .shp valido.")
            return

        try:
            encoding, fields, rows, shapes = load_shapefile_data_auto(shp_path)
        except UnicodeDecodeError as exc:
            messagebox.showerror("Error al decodificar", f"No se pudo decodificar el shapefile.\n{exc}")
            return
        except Exception as exc:
            messagebox.showerror("Error al cargar", str(exc))
            return

        self.fields = fields
        self.rows = rows
        self.shapes = shapes
        self.tree.delete(*self.tree.get_children())
        self.tree["columns"] = fields
        for field in fields:
            self.tree.heading(field, text=field, anchor="w")
            self.tree.column(field, width=140, minwidth=70, anchor="w")
        for row in rows:
            self.tree.insert("", tk.END, values=row)

        self._build_column_mapping()
        self.status_var.set(f"SHP cargado: {len(rows)} registros, {len(fields)} campos, encoding {encoding}.")

    def _serializable_mappings(self) -> str:
        data = [
            {"db": db_column, "shp": shp_field, "active": active}
            for db_column, shp_field, active in self.column_mappings
        ]
        return json.dumps(data, ensure_ascii=True, separators=(",", ":"))

    def _deserialize_mappings(self, raw: str) -> list[tuple[str, str, bool]]:
        if not raw.strip():
            return []
        try:
            data = json.loads(raw)
        except json.JSONDecodeError:
            return []
        if not isinstance(data, list):
            return []
        result: list[tuple[str, str, bool]] = []
        for item in data:
            if not isinstance(item, dict):
                continue
            db_column = str(item.get("db") or "").strip()
            shp_field = str(item.get("shp") or "").strip()
            active = bool(item.get("active"))
            if db_column:
                result.append((db_column, shp_field, active))
        return result

    def _sync_mapping_var(self) -> None:
        serialized = self._serializable_mappings()
        if self.mapping_var.get() == serialized:
            return
        self._syncing_mapping_var = True
        try:
            self.mapping_var.set(serialized)
        finally:
            self._syncing_mapping_var = False

    def _on_mapping_var_changed(self, *_args: object) -> None:
        if self._syncing_mapping_var:
            return
        restored = self._deserialize_mappings(self.mapping_var.get())
        if not restored:
            return
        self.column_mappings = restored
        self._build_column_mapping()

    def _request_config_save(self) -> None:
        save_config = getattr(self, "_hidrasmart_save_config", None)
        if callable(save_config):
            try:
                save_config()
            except tk.TclError:
                self.root.after_idle(save_config)

    def _build_column_mapping(self) -> None:
        if not self.target_columns:
            return
        previous = {db: (shp, active) for db, shp, active in self.column_mappings}
        mappings: list[tuple[str, str, bool]] = []
        for column in self.target_columns:
            if column.name == "geometrygood":
                continue
            if column.name in previous:
                shp_field, active = previous[column.name]
                if shp_field and shp_field not in self.fields:
                    shp_field = default_source_for_column(column.name, self.fields)
                    active = bool(shp_field)
            else:
                shp_field = default_source_for_column(column.name, self.fields)
                active = bool(shp_field) and "auto_increment" not in column.extra
            mappings.append((column.name, shp_field, active))
        self.column_mappings = mappings
        self._sync_mapping_var()

    def _column_map(self) -> dict[str, str]:
        mapping: dict[str, str] = {}
        valid_fields = set(self.fields)
        for db_column, shp_field, active in self.column_mappings:
            if active and db_column and shp_field and shp_field in valid_fields:
                mapping[db_column] = shp_field
        return mapping

    def _ensure_ready(self) -> bool:
        if not self.fields or not self.rows:
            messagebox.showwarning("Sin SHP", "Carga un shapefile primero.")
            return False
        if not self.target_columns or not self.parent_columns:
            self.load_db_metadata()
        return bool(self.target_columns and self.parent_columns)

    def open_mapping_modal(self) -> None:
        if not self.fields:
            messagebox.showwarning("Sin SHP", "Carga un shapefile primero.")
            return
        if not self.target_columns:
            self.load_db_metadata()
        if not self.target_columns:
            return

        modal = tk.Toplevel(self.root)
        modal.title("Mapeo historico SHP")
        modal.transient(self.root)
        modal.grab_set()
        modal.geometry("760x620")
        modal.minsize(640, 420)
        modal.columnconfigure(0, weight=1)
        modal.rowconfigure(1, weight=1)

        header = ttk.Frame(modal, padding=(12, 12, 12, 4))
        header.grid(row=0, column=0, sticky="ew")
        header.columnconfigure(1, weight=1)
        header.columnconfigure(2, weight=1)
        ttk.Label(header, text="BBDD ge_parcelas_historico").grid(row=0, column=1, sticky="w", padx=(8, 8))
        ttk.Label(header, text="Campo SHP").grid(row=0, column=2, sticky="w", padx=(8, 0))

        container = ttk.Frame(modal, padding=(12, 0, 12, 8))
        container.grid(row=1, column=0, sticky="nsew")
        container.columnconfigure(0, weight=1)
        container.rowconfigure(0, weight=1)

        canvas = tk.Canvas(container, highlightthickness=0)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        rows_frame = ttk.Frame(canvas)
        rows_frame.columnconfigure(1, weight=1)
        rows_frame.columnconfigure(2, weight=1)
        window_id = canvas.create_window((0, 0), window=rows_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        def sync_scroll_region(_event: tk.Event | None = None) -> None:
            canvas.configure(scrollregion=canvas.bbox("all"))

        def sync_width(event: tk.Event) -> None:
            canvas.itemconfigure(window_id, width=event.width)

        rows_frame.bind("<Configure>", sync_scroll_region)
        canvas.bind("<Configure>", sync_width)
        bind_mousewheel_to_canvas(canvas, canvas)
        bind_mousewheel_to_canvas(rows_frame, canvas)

        source_values = [NO_SOURCE, *self.fields]
        row_vars: list[tuple[tk.BooleanVar, str, tk.StringVar]] = []
        current = {db: (shp, active) for db, shp, active in self.column_mappings}
        for idx, column in enumerate(self.target_columns):
            if column.name == "geometrygood":
                continue
            shp_field, active = current.get(column.name, ("", False))
            if shp_field not in self.fields:
                shp_field = default_source_for_column(column.name, self.fields)
                active = bool(shp_field) and "auto_increment" not in column.extra
            enabled_var = tk.BooleanVar(value=active)
            source_var = tk.StringVar(value=shp_field if shp_field else NO_SOURCE)

            check = ttk.Checkbutton(rows_frame, variable=enabled_var)
            check.grid(row=idx, column=0, sticky="w", padx=(0, 8), pady=3)
            bind_mousewheel_to_canvas(check, canvas)

            details = f"{column.name}  ({column.column_type})"
            if "auto_increment" in column.extra:
                details += " auto"
            ttk.Label(rows_frame, text=details).grid(row=idx, column=1, sticky="w", padx=(0, 10), pady=3)

            combo = ttk.Combobox(rows_frame, textvariable=source_var, values=source_values, state="readonly")
            disable_combobox_mousewheel(combo)
            bind_mousewheel_to_canvas(combo, canvas)
            combo.grid(row=idx, column=2, sticky="ew", pady=3)
            row_vars.append((enabled_var, column.name, source_var))

        buttons = ttk.Frame(modal, padding=(12, 0, 12, 12))
        buttons.grid(row=2, column=0, sticky="ew")
        buttons.columnconfigure(0, weight=1)

        def save_mapping() -> None:
            selected: list[tuple[str, str, bool]] = []
            seen_sources: set[str] = set()
            for enabled_var, db_column, source_var in row_vars:
                source = source_var.get().strip()
                if source == NO_SOURCE:
                    source = ""
                active = bool(enabled_var.get() and source)
                if active:
                    if source in seen_sources:
                        messagebox.showwarning("Mapeo duplicado", f"El campo SHP esta repetido: {source}")
                        return
                    seen_sources.add(source)
                selected.append((db_column, source, active))
            self.column_mappings = selected
            self._sync_mapping_var()
            self._request_config_save()
            modal.destroy()

        ttk.Button(buttons, text="Cancelar", command=modal.destroy).grid(row=0, column=1, sticky="e")
        ttk.Button(buttons, text="Guardar", command=save_mapping).grid(row=0, column=2, sticky="e", padx=(8, 0))

    def _selected_record(self) -> tuple[int, dict[str, str]] | None:
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("Sin registro", "Selecciona un registro del shapefile.")
            return None
        item_id = selected[0]
        values = list(self.tree.item(item_id, "values"))
        row_index = self.tree.index(item_id)
        record = {
            field: str(values[idx]) if idx < len(values) else ""
            for idx, field in enumerate(self.fields)
        }
        return row_index, record

    def _on_tree_double_click(self, event: tk.Event) -> str:
        row_id = self.tree.identify_row(event.y)
        if row_id:
            self.tree.selection_set(row_id)
            self.tree.focus(row_id)
            self.compare_selected_record()
        return "break"

    def _refcat_source_field(self) -> str:
        mapping = self._column_map()
        return mapping.get("refCat", "")

    def _fecha_baja_source_field(self) -> str:
        mapping = self._column_map()
        return mapping.get("fechaBaja", "")

    def _row_has_fecha_baja(self, row: list[str], field_indexes: dict[str, int] | None = None) -> bool:
        field = self._fecha_baja_source_field()
        if not field:
            raise ValueError("Mapea una columna SHP hacia ge_parcelas_historico.fechaBaja.")
        indexes = field_indexes or {field_name: idx for idx, field_name in enumerate(self.fields)}
        idx = indexes[field]
        value = row[idx] if idx < len(row) else ""
        return bool(parse_date(value))

    def _tipo_field(self) -> str:
        for field in self.fields:
            if field.strip().lower() == "tipo":
                return field
        return ""

    def _row_has_tipo_r(self, row: list[str], field_indexes: dict[str, int] | None = None) -> bool:
        field = self._tipo_field()
        if not field:
            raise ValueError("El SHP debe tener campo TIPO para filtrar solo registros R.")
        indexes = field_indexes or {field_name: idx for idx, field_name in enumerate(self.fields)}
        idx = indexes[field]
        value = row[idx] if idx < len(row) else ""
        return clean_cell(value).upper() == "R"

    def _refcat_values(self) -> list[str]:
        field = self._refcat_source_field()
        if not field:
            raise ValueError("Mapea una columna SHP hacia ge_parcelas_historico.refCat.")
        idx = self.fields.index(field)
        field_indexes = {field_name: index for index, field_name in enumerate(self.fields)}
        values: list[str] = []
        seen: set[str] = set()
        for row in self.rows:
            if not self._row_has_tipo_r(row, field_indexes):
                continue
            if not self._row_has_fecha_baja(row, field_indexes):
                continue
            value = clean_cell(row[idx] if idx < len(row) else "")
            if value and value not in seen:
                seen.add(value)
                values.append(value)
        return values

    def _fetch_parent_refcats(self, refcats: list[str]) -> set[str]:
        database = self.database_var.get().strip()
        conn, temp_pem, _env_path = connect_mysql(database)
        found: set[str] = set()
        try:
            with conn.cursor() as cur:
                for start in range(0, len(refcats), 800):
                    chunk = refcats[start : start + 800]
                    placeholders = ", ".join(["%s"] * len(chunk))
                    cur.execute(
                        f"SELECT refCat FROM {q_ident(PARENT_TABLE)} WHERE refCat IN ({placeholders})",
                        chunk,
                    )
                    found.update(str(row["refCat"]) for row in cur.fetchall() if row.get("refCat"))
        finally:
            conn.close()
            cleanup_temp_pem(temp_pem)
        return found

    def _signature_for_values(self, values: dict[str, Any], columns: list[ColumnInfo]) -> tuple[str, ...]:
        return tuple(compare_value_for_column(values.get(column.name), column) for column in columns)

    def _history_key_columns(self, columns: list[ColumnInfo]) -> list[ColumnInfo]:
        wanted = {"refCat", "fechaBaja"}
        key_columns = [column for column in columns if column.name in wanted]
        if {column.name for column in key_columns} != wanted:
            raise ValueError("Para detectar registros existentes se requiere mapear refCat y fechaBaja.")
        return key_columns

    def _history_key_for_values(self, values: dict[str, Any], columns: list[ColumnInfo]) -> tuple[str, ...]:
        return self._signature_for_values(values, self._history_key_columns(columns))

    def _fetch_existing_history_signatures(
        self,
        database: str,
        columns: list[ColumnInfo],
        refcats: list[str],
    ) -> set[tuple[str, ...]]:
        if not refcats:
            return set()
        select_sql = ", ".join(q_ident(column.name) for column in columns)
        signatures: set[tuple[str, ...]] = set()
        conn, temp_pem, _env_path = connect_mysql(database)
        try:
            with conn.cursor() as cur:
                for start in range(0, len(refcats), 800):
                    chunk = refcats[start : start + 800]
                    placeholders = ", ".join(["%s"] * len(chunk))
                    cur.execute(
                        f"SELECT {select_sql} FROM {q_ident(TARGET_TABLE)} "
                        f"WHERE {q_ident('refCat')} IN ({placeholders})",
                        chunk,
                    )
                    for row in cur.fetchall():
                        signatures.add(self._signature_for_values(row, columns))
        finally:
            conn.close()
            cleanup_temp_pem(temp_pem)
        return signatures

    def _fetch_existing_history_rows(
        self,
        database: str,
        columns: list[ColumnInfo],
        refcats: list[str],
        *,
        include_geometry: bool,
    ) -> dict[tuple[str, ...], list[dict[str, Any]]]:
        if not refcats:
            return {}
        selected_names = [column.name for column in columns]
        select_parts = [q_ident("id")]
        select_parts.extend(q_ident(name) for name in selected_names if name != "id")
        if include_geometry:
            select_parts.append(f"ST_AsText({q_ident('geometrygood')}) AS geometrygood_wkt")

        rows_by_key: dict[tuple[str, ...], list[dict[str, Any]]] = {}
        conn, temp_pem, _env_path = connect_mysql(database)
        try:
            with conn.cursor() as cur:
                for start in range(0, len(refcats), 800):
                    chunk = refcats[start : start + 800]
                    placeholders = ", ".join(["%s"] * len(chunk))
                    cur.execute(
                        f"SELECT {', '.join(select_parts)} FROM {q_ident(TARGET_TABLE)} "
                        f"WHERE {q_ident('refCat')} IN ({placeholders})",
                        chunk,
                    )
                    for row in cur.fetchall():
                        key = self._history_key_for_values(row, columns)
                        rows_by_key.setdefault(key, []).append(row)
        finally:
            conn.close()
            cleanup_temp_pem(temp_pem)
        return rows_by_key

    def _build_update_for_missing_fields(
        self,
        database: str,
        existing_row: dict[str, Any],
        source_values: dict[str, Any],
        columns: list[ColumnInfo],
        geometry_wkt: str,
    ) -> str:
        assignments: list[str] = []
        for column in columns:
            if column.name in {"id", "refCat", "fechaBaja"}:
                continue
            db_value = compare_value_for_column(existing_row.get(column.name), column)
            shp_value = compare_value_for_column(source_values.get(column.name), column)
            if shp_value and db_value != shp_value:
                assignments.append(
                    f"{q_ident(column.name)} = {sql_value_for_column(source_values.get(column.name), column)}"
                )

        if self.include_geometry_var.get() and geometry_wkt and not clean_cell(existing_row.get("geometrygood_wkt")):
            assignments.append(f"{q_ident('geometrygood')} = {sql_geometry(geometry_wkt)}")

        row_id = clean_cell(existing_row.get("id"))
        if not assignments or not row_id:
            return ""
        return (
            f"UPDATE {q_table(database, TARGET_TABLE)} "
            f"SET {', '.join(assignments)} "
            f"WHERE {q_ident('id')} = {sql_number(row_id)};"
        )

    def _fetch_current_parcels_area(self, database: str) -> Any:
        conn, temp_pem, _env_path = connect_mysql(database)
        try:
            with conn.cursor() as cur:
                cur.execute(
                    f"SELECT ST_AsText({q_ident('geometrygood')}) AS wkt "
                    f"FROM {q_ident(PARENT_TABLE)} "
                    f"WHERE {q_ident('geometrygood')} IS NOT NULL"
                )
                rows = cur.fetchall()
        finally:
            conn.close()
            cleanup_temp_pem(temp_pem)

        geometries: list[Any] = []
        for row in rows:
            raw_wkt = clean_cell(row.get("wkt"))
            if not raw_wkt:
                continue
            try:
                geometry = wkt_loads(raw_wkt)
                if geometry.is_empty:
                    continue
                if not geometry.is_valid:
                    geometry = geometry.buffer(0)
                geometries.append(geometry)
            except Exception:
                continue

        if not geometries:
            raise ValueError(
                f"No hay geometrías utilizables en {database}.{PARENT_TABLE}.geometrygood "
                "para construir el área de la balsa."
            )

        area = unary_union(geometries)
        if not area.is_valid:
            area = area.buffer(0)
        if area.is_empty:
            raise ValueError(f"El área generada desde {database}.{PARENT_TABLE} está vacía.")
        return area

    def _batch_size(self) -> int | None:
        value = self.batch_mode_var.get().strip()
        match = re.search(r"\d+", value)
        return int(match.group(0)) if match else None

    def _build_insert_blocks(
        self,
        verb: str,
        database: str,
        insert_columns: list[str],
        value_rows: list[str],
    ) -> list[str]:
        if not value_rows:
            return []

        batch_size = self._batch_size()
        if batch_size is None:
            batches = [value_rows]
        else:
            batches = [value_rows[start : start + batch_size] for start in range(0, len(value_rows), batch_size)]

        blocks: list[str] = []
        for index, batch in enumerate(batches, start=1):
            block_lines: list[str] = []
            if batch_size is not None:
                block_lines.append(f"-- Lote {index}/{len(batches)}: {len(batch)} registros")
            block_lines.append(f"{verb} INTO {q_table(database, TARGET_TABLE)} ({', '.join(insert_columns)})")
            block_lines.append("VALUES")
            block_lines.append(",\n".join(batch) + ";")
            blocks.append("\n".join(block_lines))
        return blocks

    def _build_update_blocks(self, update_rows: list[str]) -> list[str]:
        if not update_rows:
            return []
        batch_size = self._batch_size()
        if batch_size is None:
            batches = [update_rows]
        else:
            batches = [update_rows[start : start + batch_size] for start in range(0, len(update_rows), batch_size)]

        blocks: list[str] = []
        for index, batch in enumerate(batches, start=1):
            block_lines: list[str] = []
            if batch_size is not None:
                block_lines.append(f"-- Lote UPDATE {index}/{len(batches)}: {len(batch)} registros")
            block_lines.extend(batch)
            blocks.append("\n".join(block_lines))
        return blocks

    def validate_refcats(self) -> None:
        if not self._ensure_ready():
            return
        try:
            refcats = self._refcat_values()
            found = self._fetch_parent_refcats(refcats)
        except Exception as exc:
            messagebox.showerror("Error validando refCat", str(exc))
            return
        missing = [value for value in refcats if value not in found]
        lines = [
            f"BBDD: {self.database_var.get().strip()}",
            "Filtro: solo filas con fechaBaja valida.",
            f"SHP refCat unicos con fechaBaja: {len(refcats)}",
            f"Existen en {PARENT_TABLE}: {len(found)}",
            f"No existen en {PARENT_TABLE}: {len(missing)}",
            "",
        ]
        if missing:
            lines.append("Primeros refCat sin parcela actual:")
            lines.extend(missing[:500])
            if len(missing) > 500:
                lines.append(f"... {len(missing) - 500} mas")
        else:
            lines.append("Todos los refCat mapeados existen en ge_parcelas.")
        self._show_text_output("Validacion refCat", "\n".join(lines))
        self.status_var.set(f"Validacion refCat: {len(found)} existen, {len(missing)} faltan.")

    def _select_expr(self, columns: list[ColumnInfo], table_alias: str = "") -> str:
        prefix = f"{q_ident(table_alias)}." if table_alias else ""
        parts: list[str] = []
        for column in columns:
            if column.name == "geometrygood":
                parts.append(f"ST_AsText({prefix}{q_ident(column.name)}) AS geometrygood_wkt")
            else:
                parts.append(f"{prefix}{q_ident(column.name)}")
        return ", ".join(parts)

    def _fetch_records_by_refcat(self, table: str, columns: list[ColumnInfo], refcat: str) -> list[dict[str, Any]]:
        database = self.database_var.get().strip()
        conn, temp_pem, _env_path = connect_mysql(database)
        try:
            with conn.cursor() as cur:
                cur.execute(
                    f"SELECT {self._select_expr(columns)} FROM {q_ident(table)} "
                    "WHERE refCat = %s ORDER BY refCat",
                    (refcat,),
                )
                rows = list(cur.fetchall())
        finally:
            conn.close()
            cleanup_temp_pem(temp_pem)
        for row in rows:
            row["origen"] = table
        return rows

    def compare_selected_record(self) -> None:
        if not self._ensure_ready():
            return
        selected = self._selected_record()
        if selected is None:
            return
        _idx, record = selected
        field = self._refcat_source_field()
        if not field:
            messagebox.showwarning("Sin refCat", "Mapea un campo SHP hacia refCat.")
            return
        refcat = clean_cell(record.get(field))
        if not refcat:
            messagebox.showwarning("Sin refCat", "El registro seleccionado no tiene refCat.")
            return
        try:
            parent_rows = self._fetch_records_by_refcat(PARENT_TABLE, self.parent_columns, refcat)
            history_rows = self._fetch_records_by_refcat(TARGET_TABLE, self.target_columns, refcat)
        except Exception as exc:
            messagebox.showerror("Error consultando BBDD", str(exc))
            return
        self._populate_results(parent_rows + history_rows)
        self.status_var.set(f"refCat {refcat}: {len(parent_rows)} actual, {len(history_rows)} historico.")

    def _populate_results(self, rows: list[dict[str, Any]]) -> None:
        self.result_tree.delete(*self.result_tree.get_children())
        self.result_tree["columns"] = ()
        if not rows:
            return

        columns: list[str] = ["origen"]
        for row in rows:
            for key in row:
                if key not in columns:
                    columns.append(key)

        self.result_tree["columns"] = columns
        for column in columns:
            self.result_tree.heading(column, text=column, anchor="w")
            self.result_tree.column(column, width=max(90, min(260, len(column) * 11)), minwidth=70, anchor="w")
        for row in rows:
            self.result_tree.insert("", tk.END, values=[format_value(row.get(column)) for column in columns])

    def _show_text_output(self, title: str, text_value: str) -> None:
        modal = tk.Toplevel(self.root)
        modal.title(title)
        modal.geometry("1000x700")
        modal.minsize(700, 420)
        modal.columnconfigure(0, weight=1)
        modal.rowconfigure(0, weight=1)

        frame = ttk.Frame(modal, padding=8)
        frame.grid(row=0, column=0, sticky="nsew")
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)

        text = tk.Text(frame, wrap="none", font=("Menlo", 11))
        y_scroll = ttk.Scrollbar(frame, orient="vertical", command=text.yview)
        x_scroll = ttk.Scrollbar(frame, orient="horizontal", command=text.xview)
        text.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        text.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        text.insert("1.0", text_value)

        buttons = ttk.Frame(modal, padding=(8, 0, 8, 8))
        buttons.grid(row=1, column=0, sticky="ew")
        buttons.columnconfigure(0, weight=1)

        def copy_to_clipboard() -> None:
            modal.clipboard_clear()
            modal.clipboard_append(text.get("1.0", "end-1c"))

        ttk.Button(buttons, text="Copiar", command=copy_to_clipboard).grid(row=0, column=1, sticky="e")

    def _show_paged_text_output(self, title: str, pages: list[str]) -> None:
        if not pages:
            self._show_text_output(title, "")
            return

        modal = tk.Toplevel(self.root)
        modal.title(title)
        modal.geometry("1000x700")
        modal.minsize(700, 420)
        modal.columnconfigure(0, weight=1)
        modal.rowconfigure(0, weight=1)

        frame = ttk.Frame(modal, padding=8)
        frame.grid(row=0, column=0, sticky="nsew")
        frame.columnconfigure(0, weight=1)
        frame.rowconfigure(0, weight=1)

        text = tk.Text(frame, wrap="none", font=("Menlo", 11))
        y_scroll = ttk.Scrollbar(frame, orient="vertical", command=text.yview)
        x_scroll = ttk.Scrollbar(frame, orient="horizontal", command=text.xview)
        text.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        text.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")

        buttons = ttk.Frame(modal, padding=(8, 0, 8, 8))
        buttons.grid(row=1, column=0, sticky="ew")
        buttons.columnconfigure(2, weight=1)

        page_index = tk.IntVar(value=0)
        page_label = tk.StringVar()

        def render_page() -> None:
            index = page_index.get()
            text.delete("1.0", tk.END)
            text.insert("1.0", pages[index])
            text.see("1.0")
            page_label.set(f"Lote {index + 1}/{len(pages)}")
            prev_button.configure(state="normal" if index > 0 else "disabled")
            next_button.configure(state="normal" if index < len(pages) - 1 else "disabled")

        def previous_page() -> None:
            if page_index.get() > 0:
                page_index.set(page_index.get() - 1)
                render_page()

        def next_page() -> None:
            if page_index.get() < len(pages) - 1:
                page_index.set(page_index.get() + 1)
                render_page()

        def copy_to_clipboard() -> None:
            modal.clipboard_clear()
            modal.clipboard_append(text.get("1.0", "end-1c"))

        prev_button = ttk.Button(buttons, text="←", width=4, command=previous_page)
        prev_button.grid(row=0, column=0, sticky="w")
        next_button = ttk.Button(buttons, text="→", width=4, command=next_page)
        next_button.grid(row=0, column=1, sticky="w", padx=(6, 12))
        ttk.Label(buttons, textvariable=page_label).grid(row=0, column=2, sticky="w")
        ttk.Button(buttons, text="Copiar lote", command=copy_to_clipboard).grid(row=0, column=3, sticky="e")

        modal.bind("<Left>", lambda _event: previous_page())
        modal.bind("<Right>", lambda _event: next_page())
        render_page()

    def generate_inserts(self) -> None:
        if not self._ensure_ready():
            return
        mapping = self._column_map()
        if not mapping and not self.include_geometry_var.get():
            messagebox.showwarning("Sin mapeo", "Define al menos una columna o activa geometrygood.")
            return

        database = self.database_var.get().strip()
        shp_path = Path(self.shp_var.get()).expanduser()
        column_by_name = {column.name: column for column in self.target_columns}
        if "fechaBaja" not in mapping:
            messagebox.showwarning(
                "Sin fechaBaja",
                "Mapea una columna SHP hacia fechaBaja. El historico solo inserta filas con fecha de baja.",
            )
            return
        if "refCat" not in mapping:
            messagebox.showwarning(
                "Sin refCat",
                "Mapea una columna SHP hacia refCat para comprobar que registros faltan en el historico.",
            )
            return
        selected_columns = [
            column_by_name[db_column]
            for db_column in mapping
            if db_column in column_by_name and column_by_name[db_column].name != "geometrygood"
        ]
        try:
            source_refcats = self._refcat_values()
            existing_rows = self._fetch_existing_history_rows(
                database,
                selected_columns,
                source_refcats,
                include_geometry=self.include_geometry_var.get(),
            )
            current_parcels_area = self._fetch_current_parcels_area(database)
        except Exception as exc:
            messagebox.showerror("Error consultando BBDD", str(exc))
            return

        wkt_list: list[str] = [""] * len(self.rows)
        geometry_list: list[Any | None] = [None] * len(self.rows)
        try:
            transformer = build_transformer(shp_path)
            wkt_list, geometry_list, geometry_errors = self._build_geometry_cache(transformer)
        except Exception as exc:
            messagebox.showerror("Error geometria", str(exc))
            return

        verb = "INSERT IGNORE" if self.insert_ignore_var.get() else "INSERT"
        header_lines: list[str] = [
            f"USE {q_ident(database)};",
            "START TRANSACTION;",
            "",
            f"-- Destino: {database}.{TARGET_TABLE}",
            f"-- Relacion: {TARGET_TABLE}.refCat -> {PARENT_TABLE}.refCat",
            "-- Filtro atributos: SHP.TIPO = 'R'",
            f"-- Filtro espacial: SHP intersecta el área union de {database}.{PARENT_TABLE}.geometrygood",
            "",
        ]

        count = 0
        skipped = 0
        skipped_without_fecha_baja = 0
        skipped_existing = 0
        skipped_source_duplicates = 0
        skipped_outside_area = 0
        skipped_tipo = 0
        updates_count = 0
        existing_without_update = 0
        field_indexes = {field: idx for idx, field in enumerate(self.fields)}
        insert_columns = [q_ident(column.name) for column in selected_columns]
        if self.include_geometry_var.get():
            insert_columns.append(q_ident("geometrygood"))
        value_rows: list[str] = []
        update_rows: list[str] = []
        emitted_keys = set(existing_rows)

        for row_index, row in enumerate(self.rows):
            if not self._row_has_tipo_r(row, field_indexes):
                skipped_tipo += 1
                continue

            if not self._row_has_fecha_baja(row, field_indexes):
                skipped_without_fecha_baja += 1
                continue

            values_sql: list[str] = []
            source_values: dict[str, Any] = {}

            for column in selected_columns:
                shp_field = mapping[column.name]
                idx = field_indexes[shp_field]
                value = row[idx] if idx < len(row) else ""
                source_values[column.name] = value
                values_sql.append(sql_value_for_column(value, column))

            history_key = self._history_key_for_values(source_values, selected_columns)
            existing_for_key = existing_rows.get(history_key, [])
            if existing_for_key:
                update_sql = ""
                if self.generate_updates_var.get():
                    for existing_row in existing_for_key:
                        update_sql = self._build_update_for_missing_fields(
                            database,
                            existing_row,
                            source_values,
                            selected_columns,
                            wkt_list[row_index],
                        )
                        if update_sql:
                            break
                if update_sql:
                    update_rows.append(update_sql)
                    updates_count += 1
                else:
                    existing_without_update += 1
                skipped_existing += 1
                continue
            if history_key in emitted_keys:
                skipped_source_duplicates += 1
                continue

            shp_geometry = geometry_list[row_index]
            if shp_geometry is None:
                skipped += 1
                continue
            if not current_parcels_area.intersects(shp_geometry):
                skipped_outside_area += 1
                continue

            if self.include_geometry_var.get():
                wkt = wkt_list[row_index]
                if not wkt:
                    skipped += 1
                    continue
                values_sql.append(sql_geometry(wkt))

            if not values_sql:
                skipped += 1
                continue

            value_rows.append(f"({', '.join(values_sql)})")
            emitted_keys.add(history_key)
            count += 1

        insert_block_texts = self._build_insert_blocks(verb, database, insert_columns, value_rows)
        update_block_texts = self._build_update_blocks(update_rows)
        output_blocks = insert_block_texts + update_block_texts
        insert_blocks = len(insert_block_texts)
        update_blocks = len(update_block_texts)

        summary_lines = [
            "COMMIT;",
            f"-- INSERTs emitidos: {insert_blocks}",
            f"-- UPDATES emitidos: {updates_count}",
            f"-- Registros insertables: {count}",
        ]
        if skipped_existing:
            summary_lines.append(f"-- Filas con clave historica ya existente en {TARGET_TABLE}: {skipped_existing}")
        if existing_without_update:
            summary_lines.append(f"-- Filas existentes sin campos faltantes actualizables: {existing_without_update}")
        if skipped_source_duplicates:
            summary_lines.append(f"-- Filas omitidas por duplicado dentro del SHP: {skipped_source_duplicates}")
        if skipped_outside_area:
            summary_lines.append(
                f"-- Filas omitidas fuera del área actual de {database}.{PARENT_TABLE}: {skipped_outside_area}"
            )
        if skipped_tipo:
            summary_lines.append(f"-- Filas omitidas por TIPO distinto de R: {skipped_tipo}")
        if geometry_errors:
            summary_lines.append(f"-- Geometrias ignoradas por error: {geometry_errors}")
        if skipped_without_fecha_baja:
            summary_lines.append(f"-- Filas omitidas sin fechaBaja valida: {skipped_without_fecha_baja}")
        if skipped:
            summary_lines.append(f"-- Filas omitidas: {skipped}")

        if output_blocks:
            if self._batch_size() is None:
                output = "\n".join(header_lines + output_blocks + [""] + summary_lines)
                self._show_text_output("INSERTs historico SHP", output)
            else:
                pages = ["\n".join(header_lines + [block, ""] + summary_lines) for block in output_blocks]
                self._show_paged_text_output("INSERTs historico SHP", pages)
        else:
            lines = [*header_lines, "-- No hay filas validas para insertar.", "", *summary_lines]
            self._show_text_output("INSERTs historico SHP", "\n".join(lines))
        self.status_var.set(
            f"INSERTs generados: {insert_blocks}. UPDATES: {updates_count}. Registros: {count}. "
            f"Ya existentes: {skipped_existing}. Fuera de area: {skipped_outside_area}. "
            f"Tipo no R: {skipped_tipo}. "
            f"Sin fechaBaja valida: {skipped_without_fecha_baja}. "
            f"Omitidos: {skipped}."
        )

    def _build_geometry_cache(self, transformer: Any) -> tuple[list[str], list[Any | None], int]:
        wkt_list: list[str] = []
        geometry_list: list[Any | None] = []
        error_count = 0
        for shape_obj in self.shapes:
            try:
                geometry = shape_to_geometry(shape_obj, transformer)
                geometry_list.append(geometry)
                wkt_list.append(wkt_dumps(geometry, rounding_precision=15, trim=True))
            except Exception:
                geometry_list.append(None)
                wkt_list.append("")
                error_count += 1
        return wkt_list, geometry_list, error_count


def main() -> int:
    root = tk.Tk()
    try:
        HistoricoShpWindow(root)
    except Exception as exc:
        messagebox.showerror("Error inicializando", str(exc))
        return 1
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
