#!/usr/bin/env python3
"""Ventana de comprobaciones sobre una base MySQL."""

from __future__ import annotations

import datetime as dt
import html
import json
import os
import re
import tempfile
import threading
import traceback
import webbrowser
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Any, Callable
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

import pymysql
from dotenv import dotenv_values

try:
    import shapefile
except ImportError:
    shapefile = None

try:
    from pyproj import CRS, Transformer
    from shapely.geometry import mapping
    from shapely.geometry import shape as shapely_shape
    from shapely.ops import transform as shapely_transform
    from shapely.ops import unary_union
except ImportError:
    CRS = None
    Transformer = None
    mapping = None
    shapely_shape = None
    shapely_transform = None
    unary_union = None


GEOMETRY_TYPES = {
    "geometry",
    "point",
    "linestring",
    "polygon",
    "multipoint",
    "multilinestring",
    "multipolygon",
    "geometrycollection",
}
GEOMETRY_TYPE_NAMES = {item.upper() for item in GEOMETRY_TYPES}
GEOMETRY_TYPE_PATTERN = re.compile(
    r"\b(GEOMETRYCOLLECTION|MULTILINESTRING|MULTIPOLYGON|LINESTRING|MULTIPOINT|POLYGON|GEOMETRY|POINT)\b",
    re.IGNORECASE,
)
TEXT_TYPES = {
    "char",
    "varchar",
    "tinytext",
    "text",
    "mediumtext",
    "longtext",
}
WKT_RE = re.compile(
    r"^\s*(?:SRID\s*=\s*\d+\s*;\s*)?"
    r"(POINT|LINESTRING|POLYGON|MULTIPOINT|MULTILINESTRING|MULTIPOLYGON|GEOMETRYCOLLECTION)"
    r"\s*(ZM|Z|M)?\s*(?:EMPTY|\()",
    re.IGNORECASE,
)
NUMBER_RE = re.compile(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?")
SRID_RE = re.compile(r"\bSRID\s*[:=]\s*(\d+)\s*;?", re.IGNORECASE)
SOURCE_SRID_RE = re.compile(r"\b(?:SOURCE_SRID|SRID_ORIGEN|ORIGEN_SRID)\s*[:=]\s*(\d+)\s*;?", re.IGNORECASE)
SOURCE_ORDER_RE = re.compile(
    r"\b(?:SOURCE_ORDER|ORDEN_ORIGEN)\s*[:=]\s*"
    r"(REVERSE|NORMAL|EASTING_NORTHING|NORTHING_EASTING|EN|NE)\b;?",
    re.IGNORECASE,
)
COORD_ORDER_RE = re.compile(r"\b(LATLON|LONLAT)\b", re.IGNORECASE)
BOUNDS_RE = re.compile(
    r"\bBOUNDS\s*=\s*"
    r"(-?\d+(?:\.\d+)?)\s*,\s*(-?\d+(?:\.\d+)?)\s*,\s*"
    r"(-?\d+(?:\.\d+)?)\s*,\s*(-?\d+(?:\.\d+)?)",
    re.IGNORECASE,
)
IDENT_RE = re.compile(r"^[A-Za-z0-9_]+$")
TRUTHY = {"1", "true", "yes", "on"}
CONFIG_PATH = Path(__file__).resolve().parents[3] / "Sincronizar Tabla" / "config.json"
CONFIG_DATABASES_KEY = "comprobaciones_databases"
CONFIG_ENV_KEY = "comprobaciones_env"
CONFIG_EXPECTED_FORMAT_KEY = "comprobaciones_expected_format"
CONFIG_ID_COLUMN_KEY = "comprobaciones_id_column"
CONFIG_SHP_OLD_KEY = "shp_vs_shp_old"
CONFIG_SHP_NEW_KEY = "shp_vs_shp_new"
CONFIG_SHP_REFCAT_KEY = "shp_vs_shp_refcat_field"
CONFIG_SHP_TOLERANCE_KEY = "shp_vs_shp_tolerance"


@dataclass(frozen=True)
class CoordinateBounds:
    lat_min: float
    lat_max: float
    lon_min: float
    lon_max: float


@dataclass(frozen=True)
class GeometryInfo:
    geometry_type: str
    srid: int | None = None


@dataclass(frozen=True)
class GeometryExpectation:
    geometry_types: tuple[str, ...]
    srid: int | None = None
    source_srid: int | None = None
    source_order: str = "NORMAL"
    coordinate_order: str | None = None
    bounds: CoordinateBounds | None = None


@dataclass(frozen=True)
class UpdateEntry:
    schema: str
    table: str
    geometry_column: str
    id_column: str
    id_value: Any
    value_sql: str


@dataclass(frozen=True)
class ShpParcel:
    refcat: str
    geometry: Any
    properties: dict[str, str]


@dataclass(frozen=True)
class ShpComparisonResult:
    old_path: Path
    new_path: Path
    old_count: int
    new_count: int
    unchanged_count: int
    changed: list[tuple[ShpParcel, ShpParcel]]
    deleted: list[ShpParcel]
    added: list[ShpParcel]
    old_duplicates: list[str]
    new_duplicates: list[str]
    map_path: Path


def q_ident(identifier: str) -> str:
    return "`" + identifier.replace("`", "``") + "`"


def q_table(schema: str, table: str) -> str:
    return f"{q_ident(schema)}.{q_ident(table)}"


def out_ident(identifier: str) -> str:
    return identifier


def out_table(schema: str, table: str) -> str:
    return f"{out_ident(schema)}.{out_ident(table)}"


def split_schema_table(full_name: str, default_schema: str) -> tuple[str, str]:
    text = (full_name or "").strip()
    if not text:
        raise ValueError("Debes indicar una tabla.")
    parts = text.split(".")
    if len(parts) == 1:
        schema = default_schema
        table = parts[0]
    elif len(parts) == 2:
        schema, table = parts
    else:
        raise ValueError("Formato de tabla invalido. Usa tabla o bbdd.tabla.")
    if not IDENT_RE.fullmatch(schema) or not IDENT_RE.fullmatch(table):
        raise ValueError(f"Nombre de tabla invalido: {full_name!r}")
    return schema, table


def load_config() -> dict[str, Any]:
    if not CONFIG_PATH.is_file():
        return {}
    try:
        with CONFIG_PATH.open("r", encoding="utf-8") as handle:
            config = json.load(handle)
    except (OSError, json.JSONDecodeError):
        return {}
    return config if isinstance(config, dict) else {}


def save_config_values(**values: Any) -> None:
    config = load_config()
    config.update(values)
    with CONFIG_PATH.open("w", encoding="utf-8") as handle:
        json.dump(config, handle, indent=2, ensure_ascii=False)
        handle.write("\n")


def parse_database_list(value: str) -> list[str]:
    names: list[str] = []
    seen: set[str] = set()
    for item in re.split(r"[\s,;]+", value or ""):
        database = item.strip()
        if not database:
            continue
        if not IDENT_RE.fullmatch(database):
            raise ValueError(f"Nombre de base de datos invalido: {database!r}")
        if database not in seen:
            names.append(database)
            seen.add(database)
    return names


def format_database_list(databases: list[str]) -> str:
    return ", ".join(databases)


def ensure_shp_dependencies() -> None:
    missing = []
    if shapefile is None:
        missing.append("pyshp")
    if CRS is None or Transformer is None:
        missing.append("pyproj")
    if shapely_shape is None or shapely_transform is None or mapping is None or unary_union is None:
        missing.append("shapely")
    if missing:
        raise RuntimeError(
            "Faltan dependencias para SHP vs SHP: "
            + ", ".join(dict.fromkeys(missing))
            + ". Instala con: python3 -m pip install pyshp shapely pyproj"
        )


def detect_shp_encoding(shp_path: Path) -> str:
    cpg_path = shp_path.with_suffix(".cpg")
    if cpg_path.is_file():
        encoding = cpg_path.read_text(encoding="utf-8", errors="replace").strip()
        if encoding:
            return encoding
    for fallback in ("utf-8", "cp1252", "latin1"):
        try:
            with shapefile.Reader(str(shp_path), encoding=fallback) as reader:
                reader.record(0)
            return fallback
        except Exception:
            continue
    return "latin1"


def validate_shp_path(value: str, label: str) -> Path:
    path = Path(value).expanduser().resolve()
    if not path.is_file() or path.suffix.lower() != ".shp":
        raise FileNotFoundError(f"{label}: selecciona un fichero .shp valido.")
    return path


def normalize_refcat(value: Any) -> str:
    return "" if value is None else str(value).strip().upper()


def clean_shp_value(value: Any) -> str:
    return "" if value is None else str(value).strip()


def build_shp_transformer(shp_path: Path) -> Any:
    prj_path = shp_path.with_suffix(".prj")
    if not prj_path.exists():
        prj_path = shp_path.with_suffix(".PRJ")
    if not prj_path.exists():
        raise FileNotFoundError(f"No existe el archivo de proyeccion para {shp_path.name}: {prj_path}")
    source_crs = CRS.from_wkt(prj_path.read_text(encoding="utf-8", errors="replace"))
    return Transformer.from_crs(source_crs, CRS.from_epsg(4326), always_xy=True).transform


def normalize_shp_geometry(geometry: Any) -> Any:
    if geometry is None or geometry.is_empty:
        return None
    if not geometry.is_valid:
        geometry = geometry.buffer(0)
    if geometry.is_empty:
        return None
    return geometry


def read_shp_parcels(shp_path: Path, refcat_field: str) -> tuple[dict[str, ShpParcel], list[str], int]:
    ensure_shp_dependencies()
    field_key = refcat_field.strip().upper()
    if not field_key:
        raise ValueError("Debes indicar el campo REFCAT.")

    transformer = build_shp_transformer(shp_path)
    grouped_geometries: dict[str, list[Any]] = {}
    grouped_properties: dict[str, dict[str, str]] = {}
    total = 0

    with shapefile.Reader(str(shp_path), encoding=detect_shp_encoding(shp_path), encodingErrors="replace") as reader:
        field_names = [field[0] for field in reader.fields[1:]]
        upper_to_field = {name.upper(): name for name in field_names}
        if field_key not in upper_to_field:
            raise ValueError(f"El SHP no tiene el campo {refcat_field!r}: {shp_path}")
        actual_refcat_field = upper_to_field[field_key]

        for shape_record in reader.iterShapeRecords():
            total += 1
            properties = {
                field_name: clean_shp_value(value)
                for field_name, value in zip(field_names, shape_record.record)
            }
            refcat = normalize_refcat(properties.get(actual_refcat_field))
            if not refcat:
                continue
            geometry = shapely_shape(shape_record.shape.__geo_interface__)
            geometry = shapely_transform(transformer, geometry)
            geometry = normalize_shp_geometry(geometry)
            if geometry is None:
                continue
            grouped_geometries.setdefault(refcat, []).append(geometry)
            grouped_properties.setdefault(refcat, properties)

    parcels: dict[str, ShpParcel] = {}
    duplicates = sorted(refcat for refcat, geometries in grouped_geometries.items() if len(geometries) > 1)
    for refcat, geometries in grouped_geometries.items():
        geometry = geometries[0] if len(geometries) == 1 else normalize_shp_geometry(unary_union(geometries))
        if geometry is None:
            continue
        parcels[refcat] = ShpParcel(refcat=refcat, geometry=geometry, properties=grouped_properties.get(refcat, {}))
    return parcels, duplicates, total


def shp_geometries_equal(old_geometry: Any, new_geometry: Any, tolerance: float) -> bool:
    if old_geometry.equals(new_geometry):
        return True
    if tolerance <= 0:
        return False
    try:
        if old_geometry.hausdorff_distance(new_geometry) <= tolerance:
            return abs(float(old_geometry.area) - float(new_geometry.area)) <= tolerance
    except Exception:
        return False
    return False


def shp_feature(parcel: ShpParcel, status: str, source: str) -> dict[str, Any]:
    props = dict(parcel.properties)
    props.update({"REFCAT": parcel.refcat, "estado": status, "origen": source})
    return {
        "type": "Feature",
        "properties": props,
        "geometry": mapping(parcel.geometry),
    }


def shp_feature_collection(features: list[dict[str, Any]]) -> dict[str, Any]:
    return {"type": "FeatureCollection", "features": features}


def json_for_script(value: Any) -> str:
    return json.dumps(value, ensure_ascii=False).replace("</", "<\\/")


def build_shp_map_html(
    old_path: Path,
    new_path: Path,
    changed: list[tuple[ShpParcel, ShpParcel]],
    deleted: list[ShpParcel],
    added: list[ShpParcel],
) -> str:
    old_changed_features = [shp_feature(old, "Geometria anterior cambiada", "SHP anterior") for old, _new in changed]
    new_changed_features = [shp_feature(new, "Geometria nueva ajustada", "SHP nuevo") for _old, new in changed]
    deleted_features = [shp_feature(parcel, "REFCAT eliminado", "SHP anterior") for parcel in deleted]
    added_features = [shp_feature(parcel, "REFCAT nuevo", "SHP nuevo") for parcel in added]

    data = {
        "oldChanged": shp_feature_collection(old_changed_features),
        "newChanged": shp_feature_collection(new_changed_features),
        "deleted": shp_feature_collection(deleted_features),
        "added": shp_feature_collection(added_features),
    }
    title = "SHP vs SHP - Cambios de parcelas"
    return f"""<!doctype html>
<html lang="es">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{html.escape(title)}</title>
  <link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css">
  <style>
    html, body, #map {{ height: 100%; margin: 0; }}
    body {{ font-family: Arial, sans-serif; }}
    .panel {{
      position: absolute; top: 12px; right: 12px; z-index: 1000;
      background: white; border-radius: 6px; box-shadow: 0 2px 12px rgba(0,0,0,.22);
      padding: 10px 12px; min-width: 260px; max-width: 360px; font-size: 13px;
    }}
    .panel h1 {{ font-size: 16px; margin: 0 0 8px; }}
    .panel p {{ margin: 4px 0; }}
    .legend {{ display: grid; gap: 4px; margin-top: 8px; }}
    .legend span {{ display: inline-block; width: 14px; height: 14px; margin-right: 6px; vertical-align: -2px; }}
    .old {{ background: #f59e0b; }}
    .new {{ background: #2563eb; }}
    .deleted {{ background: #dc2626; }}
    .added {{ background: #16a34a; }}
  </style>
</head>
<body>
  <div id="map"></div>
  <div class="panel">
    <h1>SHP vs SHP</h1>
    <p><strong>Anterior:</strong> {html.escape(old_path.name)}</p>
    <p><strong>Nuevo:</strong> {html.escape(new_path.name)}</p>
    <p><strong>Cambiadas:</strong> {len(changed)} | <strong>Eliminadas:</strong> {len(deleted)} | <strong>Nuevas:</strong> {len(added)}</p>
    <div class="legend">
      <div><span class="old"></span>Geometria anterior de parcela cambiada</div>
      <div><span class="new"></span>Geometria nueva ajustada</div>
      <div><span class="deleted"></span>REFCAT eliminado</div>
      <div><span class="added"></span>REFCAT nuevo</div>
    </div>
  </div>
  <script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
  <script>
    const data = {json_for_script(data)};
    const map = L.map('map', {{ preferCanvas: true }});
    L.tileLayer('https://{{s}}.tile.openstreetmap.org/{{z}}/{{x}}/{{y}}.png', {{
      maxZoom: 22,
      attribution: '&copy; OpenStreetMap'
    }}).addTo(map);

    function esc(value) {{
      return String(value ?? '').replace(/[&<>"']/g, ch => ({{
        '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
      }}[ch]));
    }}
    function popup(feature) {{
      const p = feature.properties || {{}};
      const keys = Object.keys(p).filter(k => !['estado', 'origen'].includes(k)).slice(0, 12);
      const rows = keys.map(k => `<tr><th>${{esc(k)}}</th><td>${{esc(p[k])}}</td></tr>`).join('');
      return `<strong>${{esc(p.estado)}}</strong><br><strong>Origen:</strong> ${{esc(p.origen)}}<table>${{rows}}</table>`;
    }}
    function addLayer(name, collection, style) {{
      const layer = L.geoJSON(collection, {{
        style,
        onEachFeature: (feature, lyr) => lyr.bindPopup(popup(feature))
      }});
      overlays[name] = layer;
      if (collection.features.length) layer.addTo(map);
      return layer;
    }}

    const overlays = {{}};
    const layers = [
      addLayer('Geometria anterior cambiada', data.oldChanged, {{ color: '#f59e0b', weight: 2, dashArray: '7 5', fillOpacity: 0.10 }}),
      addLayer('Geometria nueva ajustada', data.newChanged, {{ color: '#2563eb', weight: 2, fillOpacity: 0.18 }}),
      addLayer('REFCAT eliminado', data.deleted, {{ color: '#dc2626', weight: 2, fillOpacity: 0.28 }}),
      addLayer('REFCAT nuevo', data.added, {{ color: '#16a34a', weight: 2, fillOpacity: 0.28 }})
    ];
    L.control.layers(null, overlays, {{ collapsed: false }}).addTo(map);

    const bounds = L.latLngBounds([]);
    layers.forEach(layer => {{
      if (layer.getLayers().length) bounds.extend(layer.getBounds());
    }});
    if (bounds.isValid()) {{
      map.fitBounds(bounds.pad(0.08));
    }} else {{
      map.setView([39.5, -3.0], 7);
    }}
  </script>
</body>
</html>
"""


def compare_shp_files(
    old_shp_input: str,
    new_shp_input: str,
    refcat_field: str,
    tolerance_input: str,
) -> ShpComparisonResult:
    old_path = validate_shp_path(old_shp_input, "SHP anterior")
    new_path = validate_shp_path(new_shp_input, "SHP nuevo")
    tolerance_text = (tolerance_input or "0").strip().replace(",", ".")
    try:
        tolerance = float(tolerance_text)
    except ValueError as exc:
        raise ValueError(f"Tolerancia invalida: {tolerance_input!r}") from exc
    if tolerance < 0:
        raise ValueError("La tolerancia no puede ser negativa.")

    old_parcels, old_duplicates, old_total = read_shp_parcels(old_path, refcat_field)
    new_parcels, new_duplicates, new_total = read_shp_parcels(new_path, refcat_field)

    old_refcats = set(old_parcels)
    new_refcats = set(new_parcels)
    deleted = [old_parcels[refcat] for refcat in sorted(old_refcats - new_refcats)]
    added = [new_parcels[refcat] for refcat in sorted(new_refcats - old_refcats)]
    changed: list[tuple[ShpParcel, ShpParcel]] = []
    unchanged_count = 0
    for refcat in sorted(old_refcats & new_refcats):
        old_parcel = old_parcels[refcat]
        new_parcel = new_parcels[refcat]
        if shp_geometries_equal(old_parcel.geometry, new_parcel.geometry, tolerance):
            unchanged_count += 1
        else:
            changed.append((old_parcel, new_parcel))

    fd, output_name = tempfile.mkstemp(prefix="shp_vs_shp_", suffix=".html")
    os.close(fd)
    map_path = Path(output_name)
    map_path.write_text(
        build_shp_map_html(old_path, new_path, changed, deleted, added),
        encoding="utf-8",
    )
    return ShpComparisonResult(
        old_path=old_path,
        new_path=new_path,
        old_count=old_total,
        new_count=new_total,
        unchanged_count=unchanged_count,
        changed=changed,
        deleted=deleted,
        added=added,
        old_duplicates=old_duplicates,
        new_duplicates=new_duplicates,
        map_path=map_path,
    )


def parse_geometry_text(value: Any) -> GeometryInfo | None:
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    srid_match = SRID_RE.search(text)
    srid = int(srid_match.group(1)) if srid_match else None
    text_for_wkt = SRID_RE.sub("", text, count=1).strip()
    match = WKT_RE.match(text_for_wkt)
    if match:
        return GeometryInfo(match.group(1).upper(), srid)
    return None


def parse_expected_format(value: str) -> GeometryExpectation:
    text = (value or "").strip()
    if not text:
        raise ValueError("Debes indicar el formato de geometria esperado.")

    source_srid_match = SOURCE_SRID_RE.search(text)
    source_srid = int(source_srid_match.group(1)) if source_srid_match else None
    if source_srid_match:
        text = SOURCE_SRID_RE.sub("", text, count=1)

    source_order_match = SOURCE_ORDER_RE.search(text)
    source_order = source_order_match.group(1).upper() if source_order_match else "NORMAL"
    if source_order in {"NE", "NORTHING_EASTING"}:
        source_order = "REVERSE"
    if source_order in {"EN", "EASTING_NORTHING"}:
        source_order = "NORMAL"
    if source_order_match:
        text = SOURCE_ORDER_RE.sub("", text, count=1)

    bounds_match = BOUNDS_RE.search(text)
    bounds = None
    if bounds_match:
        bounds = CoordinateBounds(
            lat_min=float(bounds_match.group(1)),
            lat_max=float(bounds_match.group(2)),
            lon_min=float(bounds_match.group(3)),
            lon_max=float(bounds_match.group(4)),
        )
        text = BOUNDS_RE.sub("", text, count=1)

    order_match = COORD_ORDER_RE.search(text)
    coordinate_order = order_match.group(1).upper() if order_match else None
    if order_match:
        text = COORD_ORDER_RE.sub("", text, count=1)

    parsed_wkt = parse_geometry_text(text)
    if parsed_wkt:
        return GeometryExpectation(
            geometry_types=(parsed_wkt.geometry_type,),
            srid=parsed_wkt.srid,
            source_srid=source_srid,
            source_order=source_order,
            coordinate_order=coordinate_order,
            bounds=bounds,
        )

    srid_match = SRID_RE.search(text)
    srid = int(srid_match.group(1)) if srid_match else None
    text = SRID_RE.sub("", text, count=1).strip()
    if text.upper().startswith("ST_"):
        text = text[3:]
    geometry_types = tuple(dict.fromkeys(match.group(1).upper() for match in GEOMETRY_TYPE_PATTERN.finditer(text)))
    if not geometry_types:
        raise ValueError(
            "Formato de geometria no reconocido. Usa, por ejemplo: "
            "SRID=4326; MULTIPOLYGON|POINT|LINESTRING; LONLAT."
        )
    invalid_types = [item for item in geometry_types if item not in GEOMETRY_TYPE_NAMES]
    if invalid_types:
        raise ValueError(f"Tipos de geometria no reconocidos: {', '.join(invalid_types)}")
    return GeometryExpectation(
        geometry_types=geometry_types,
        srid=srid,
        source_srid=source_srid,
        source_order=source_order,
        coordinate_order=coordinate_order,
        bounds=bounds,
    )


def normalize_db_geometry_type(value: Any) -> str | None:
    if value is None:
        return None
    text = str(value).strip().upper()
    if not text:
        return None
    if text.startswith("ST_"):
        text = text[3:]
    return text


def wkt_geometry_format(value: Any) -> str | None:
    parsed = parse_geometry_text(value)
    return parsed.geometry_type if parsed else None


def wkt_dimension(value: Any) -> int:
    text = str(value or "").strip()
    if not text:
        return 2
    text = SRID_RE.sub("", text, count=1).strip()
    match = WKT_RE.match(text)
    if not match:
        return 2
    modifier = (match.group(2) or "").upper()
    if modifier == "ZM":
        return 4
    if modifier in {"Z", "M"}:
        return 3
    return 2


def extract_coordinate_pairs(value: Any) -> list[tuple[float, float]]:
    text = str(value or "").strip()
    if not text or "EMPTY" in text.upper() or "(" not in text:
        return []
    numeric_part = text[text.find("(") :]
    numbers = [float(item.group(0)) for item in NUMBER_RE.finditer(numeric_part)]
    dimension = wkt_dimension(text)
    if len(numbers) < 2:
        return []
    return [
        (numbers[index], numbers[index + 1])
        for index in range(0, len(numbers) - 1, dimension)
    ]


def swap_coordinate_order(value: Any) -> str:
    text = SRID_RE.sub("", str(value or "").strip(), count=1).strip()
    if not text or "EMPTY" in text.upper():
        return text
    dimension = wkt_dimension(text)
    matches = list(NUMBER_RE.finditer(text))
    replacements = [match.group(0) for match in matches]
    for index in range(0, len(replacements) - 1, dimension):
        replacements[index], replacements[index + 1] = replacements[index + 1], replacements[index]

    replacement_iter = iter(replacements)
    return NUMBER_RE.sub(lambda _match: next(replacement_iter), text)


def looks_like_projected_coordinates(value: Any) -> bool:
    pairs = extract_coordinate_pairs(value)
    if not pairs:
        return False
    for first, second in pairs:
        if not (100000 <= abs(first) <= 900000 and 1000000 <= abs(second) <= 10000000):
            return False
    return True


def coordinates_fit_expectation(value: Any, expectation: GeometryExpectation) -> bool:
    pairs = extract_coordinate_pairs(value)
    if not pairs:
        return False

    order = expectation.coordinate_order or "LATLON"
    for first, second in pairs:
        if order == "LATLON":
            lat, lon = first, second
        else:
            lon, lat = first, second

        if not (-90 <= lat <= 90 and -180 <= lon <= 180):
            return False

        if expectation.bounds is not None:
            bounds = expectation.bounds
            if not (bounds.lat_min <= lat <= bounds.lat_max and bounds.lon_min <= lon <= bounds.lon_max):
                return False
    return True


def coordinates_fit_order(value: Any, order: str, bounds: CoordinateBounds | None) -> bool:
    pairs = extract_coordinate_pairs(value)
    if not pairs:
        return False
    for first, second in pairs:
        if order == "LATLON":
            lat, lon = first, second
        else:
            lon, lat = first, second

        if not (-90 <= lat <= 90 and -180 <= lon <= 180):
            return False
        if bounds is not None and not (bounds.lat_min <= lat <= bounds.lat_max and bounds.lon_min <= lon <= bounds.lon_max):
            return False
    return True


def coordinate_errors(value: Any, expectation: GeometryExpectation) -> list[str]:
    if not expectation.coordinate_order and expectation.bounds is None:
        return []
    text = str(value or "").strip()
    if "EMPTY" in text.upper():
        return []
    pairs = extract_coordinate_pairs(text)
    if not pairs:
        return ["coordenadas no reconocidas"]
    if looks_like_projected_coordinates(text):
        source_srid = expectation.source_srid or 25830
        return [f"coordenadas proyectadas/UTM; convertir desde SRID {source_srid}"]
    swapped = swap_coordinate_order(text)
    if swapped != text and coordinates_fit_expectation(swapped, expectation):
        target_order = expectation.coordinate_order or "LATLON"
        return [f"orden de coordenadas inverso; se convertira a {target_order}"]

    order = expectation.coordinate_order or "LATLON"
    errors = []
    for first, second in pairs:
        if order == "LATLON":
            lat, lon = first, second
        else:
            lon, lat = first, second

        if not (-90 <= lat <= 90 and -180 <= lon <= 180):
            errors.append(f"coordenada fuera de rango lat/lon ({first}, {second})")
            break

        if expectation.bounds is not None:
            bounds = expectation.bounds
            if not (bounds.lat_min <= lat <= bounds.lat_max and bounds.lon_min <= lon <= bounds.lon_max):
                errors.append(f"coordenada fuera de BOUNDS ({first}, {second})")
                break
    return errors


def format_geometry_label(geometry_type: str, srid: Any = None) -> str:
    text = geometry_type
    if srid is not None:
        text = f"{text} SRID={srid}"
    return text


def value_to_text(value: Any) -> str:
    if value is None:
        return "NULL"
    if isinstance(value, bool):
        return "1" if value else "0"
    if isinstance(value, Decimal):
        return str(value)
    if isinstance(value, dt.datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, (dt.date, dt.time)):
        return value.isoformat()
    if isinstance(value, bytes):
        return "0x" + value.hex()
    return str(value)


def sql_literal(value: Any) -> str:
    if value is None:
        return "NULL"
    if isinstance(value, bool):
        return "1" if value else "0"
    if isinstance(value, (int, float, Decimal)):
        return str(value)
    if isinstance(value, dt.datetime):
        text = value.isoformat(sep=" ")
    elif isinstance(value, (dt.date, dt.time)):
        text = value.isoformat()
    elif isinstance(value, bytes):
        return "X'" + value.hex() + "'"
    else:
        text = str(value)
    return "'" + text.replace("\\", "\\\\").replace("'", "''") + "'"


def quote_field(text: str) -> str:
    escaped = text.replace("\\", "\\\\").replace('"', '""').replace("\r", "\\r").replace("\n", "\\n")
    return f'"{escaped}"'


def format_record(row: dict[str, Any], columns: list[str]) -> str:
    parts = []
    for column in columns:
        parts.append(quote_field(f"{column}={value_to_text(row.get(column))}"))
    return " ".join(parts)


def load_connection_env(env_file: str) -> dict[str, Any]:
    if not env_file:
        raise ValueError("Debes seleccionar un archivo .env.")
    path = Path(env_file).expanduser().resolve()
    if not path.is_file():
        raise FileNotFoundError(f"No existe el .env: {path}")

    env = dict(dotenv_values(path))
    host = str(env.get("AZURE_MYSQL_HOST") or "").strip()
    user = str(env.get("AZURE_MYSQL_USER") or env.get("USUARIO") or "").strip()
    password = str(env.get("AZURE_MYSQL_PASSWORD") or env.get("CLAVE") or "").strip()
    if not host or not user or not password:
        raise ValueError(
            "Faltan variables en el .env. Requiere AZURE_MYSQL_HOST y "
            "AZURE_MYSQL_USER/AZURE_MYSQL_PASSWORD o USUARIO/CLAVE."
        )

    env["_ENV_PATH"] = str(path)
    env["_MYSQL_HOST"] = host
    env["_MYSQL_USER"] = user
    env["_MYSQL_PASSWORD"] = password
    return env


def resolve_database(env: dict[str, Any], database_override: str) -> str:
    databases = resolve_databases(env, database_override)
    return databases[0]


def resolve_databases(env: dict[str, Any], database_override: str) -> list[str]:
    databases = parse_database_list(database_override)
    if databases:
        return databases

    database = str(env.get("AZURE_MYSQL_DATABASE_HS_IS") or env.get("AZURE_MYSQL_DATABASE") or "").strip()
    if not database:
        raise ValueError(
            "No hay base de datos. Rellena el campo BBDD o define AZURE_MYSQL_DATABASE_HS_IS/AZURE_MYSQL_DATABASE."
        )
    if not IDENT_RE.fullmatch(database):
        raise ValueError(f"Nombre de base de datos invalido: {database!r}")
    return [database]


def build_ssl_config(env: dict[str, Any]) -> tuple[dict[str, Any] | None, str | None]:
    ssl_enabled = str(env.get("AZURE_MYSQL_SSL", "")).strip().lower() in TRUTHY
    if not ssl_enabled:
        return None, None

    pem_text = str(env.get("PEM_CERTIFICATE_DDBB") or "").strip()
    if pem_text:
        fd, temp_path = tempfile.mkstemp(suffix=".pem", prefix="mysql_ca_")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as handle:
                handle.write(pem_text.replace("\\n", "\n"))
        except Exception:
            try:
                os.unlink(temp_path)
            except OSError:
                pass
            raise
        return {"ca": temp_path}, temp_path

    return {}, None


def connect_mysql(env: dict[str, Any], database: str) -> tuple[pymysql.connections.Connection, str | None]:
    ssl_config, temp_pem = build_ssl_config(env)
    kwargs: dict[str, Any] = {
        "host": env["_MYSQL_HOST"],
        "port": int(env.get("AZURE_MYSQL_PORT", 3306)),
        "user": env["_MYSQL_USER"],
        "password": env["_MYSQL_PASSWORD"],
        "database": database,
        "charset": "utf8mb4",
        "autocommit": True,
        "cursorclass": pymysql.cursors.DictCursor,
    }
    if ssl_config is not None:
        kwargs["ssl"] = ssl_config
    connection = pymysql.connect(**kwargs)
    return connection, temp_pem


def fetch_tables(connection: pymysql.connections.Connection, schema: str) -> list[str]:
    sql = """
        SELECT TABLE_NAME
        FROM information_schema.TABLES
        WHERE TABLE_SCHEMA = %s
          AND TABLE_TYPE = 'BASE TABLE'
        ORDER BY TABLE_NAME
    """
    with connection.cursor() as cursor:
        cursor.execute(sql, (schema,))
        return [str(row["TABLE_NAME"]) for row in cursor.fetchall()]


def fetch_columns(connection: pymysql.connections.Connection, schema: str, table: str) -> list[dict[str, Any]]:
    sql = """
        SELECT COLUMN_NAME, DATA_TYPE, ORDINAL_POSITION, COLUMN_KEY
        FROM information_schema.COLUMNS
        WHERE TABLE_SCHEMA = %s
          AND TABLE_NAME = %s
        ORDER BY ORDINAL_POSITION
    """
    with connection.cursor() as cursor:
        cursor.execute(sql, (schema, table))
        return [dict(row) for row in cursor.fetchall()]


def table_exists(connection: pymysql.connections.Connection, schema: str, table: str) -> bool:
    sql = """
        SELECT COUNT(*) AS cnt
        FROM information_schema.TABLES
        WHERE TABLE_SCHEMA = %s
          AND TABLE_NAME = %s
          AND TABLE_TYPE = 'BASE TABLE'
    """
    with connection.cursor() as cursor:
        cursor.execute(sql, (schema, table))
        row = cursor.fetchone()
    return bool(row and row.get("cnt", 0) > 0)


def choose_id_column(columns: list[dict[str, Any]], preferred_id_column: str) -> str | None:
    column_names = [str(column["COLUMN_NAME"]) for column in columns]
    preferred = (preferred_id_column or "").strip()
    if preferred and preferred.upper() != "AUTO":
        if preferred not in column_names:
            return None
        return preferred

    primary_key_columns = [
        str(column["COLUMN_NAME"])
        for column in columns
        if str(column.get("COLUMN_KEY") or "").upper() == "PRI"
    ]
    if len(primary_key_columns) == 1:
        return primary_key_columns[0]
    if "id" in column_names:
        return "id"
    for column_name in column_names:
        if column_name.lower().startswith("id_") or column_name.lower().startswith("id"):
            return column_name
    return None


def build_select_parts(columns: list[dict[str, Any]]) -> list[str]:
    parts = []
    for column in columns:
        name = str(column["COLUMN_NAME"])
        data_type = str(column["DATA_TYPE"]).lower()
        if data_type in GEOMETRY_TYPES:
            parts.append(f"ST_AsText({q_ident(name)}) AS {q_ident(name)}")
        else:
            parts.append(q_ident(name))
    return parts


def build_qualified_select_parts(alias: str, columns: list[dict[str, Any]]) -> list[str]:
    parts = []
    for column in columns:
        name = str(column["COLUMN_NAME"])
        data_type = str(column["DATA_TYPE"]).lower()
        qualified_name = f"{q_ident(alias)}.{q_ident(name)}"
        if data_type in GEOMETRY_TYPES:
            parts.append(f"ST_AsText({qualified_name}) AS {q_ident(name)}")
        else:
            parts.append(f"{qualified_name} AS {q_ident(name)}")
    return parts


def detect_wkt_text_columns(
    connection: pymysql.connections.Connection,
    schema: str,
    table: str,
    columns: list[dict[str, Any]],
    sample_size: int = 50,
) -> set[str]:
    detected: set[str] = set()
    text_columns = [
        str(column["COLUMN_NAME"])
        for column in columns
        if str(column["DATA_TYPE"]).lower() in TEXT_TYPES
    ]
    if not text_columns:
        return detected

    for column in text_columns:
        sql = (
            f"SELECT {q_ident(column)} AS value "
            f"FROM {q_table(schema, table)} "
            f"WHERE {q_ident(column)} IS NOT NULL AND TRIM({q_ident(column)}) <> '' "
            f"LIMIT {sample_size}"
        )
        with connection.cursor() as cursor:
            cursor.execute(sql)
            rows = cursor.fetchall()
        if any(wkt_geometry_format(row.get("value")) for row in rows):
            detected.add(column)
    return detected


def corrected_wkt_for_expectation(
    wkt: Any,
    expectation: GeometryExpectation,
    preserve_latlon_when_srid_mismatch: bool = False,
) -> str | None:
    text = str(wkt or "").strip()
    if not text:
        return None
    parsed = parse_geometry_text(text)
    if not parsed:
        return None
    text = SRID_RE.sub("", text, count=1).strip()
    if coordinate_errors(text, expectation):
        swapped = swap_coordinate_order(text)
        if (
            swapped
            and not preserve_latlon_when_srid_mismatch
            and not coordinate_errors(swapped, expectation)
        ):
            text = swapped
    if len(expectation.geometry_types) == 1 and expectation.geometry_types[0] == "MULTIPOLYGON":
        upper = text.upper()
        if upper == "POLYGON EMPTY":
            return "MULTIPOLYGON EMPTY"
        if upper.startswith("POLYGON"):
            coords = text[len("POLYGON") :].strip()
            if coords:
                return f"MULTIPOLYGON ({coords})"
    return text


def geometry_value_sql_for_expectation(
    wkt: Any,
    expectation: GeometryExpectation,
    preserve_latlon_when_srid_mismatch: bool = False,
) -> str | None:
    corrected_wkt = corrected_wkt_for_expectation(wkt, expectation, preserve_latlon_when_srid_mismatch)
    if not corrected_wkt:
        return None
    if looks_like_projected_coordinates(corrected_wkt) and expectation.srid is not None:
        source_srid = expectation.source_srid or 25830
        source_wkt = swap_coordinate_order(corrected_wkt) if expectation.source_order == "REVERSE" else corrected_wkt
        return f"ST_Transform(ST_GeomFromText({sql_literal(source_wkt)}, {source_srid}), {expectation.srid})"
    if expectation.srid is not None:
        return f"ST_GeomFromText({sql_literal(corrected_wkt)}, {expectation.srid})"
    return f"ST_GeomFromText({sql_literal(corrected_wkt)})"


def wkt_text_value_sql_for_expectation(wkt: Any, expectation: GeometryExpectation) -> str | None:
    parsed = parse_geometry_text(wkt)
    preserve_latlon_when_srid_mismatch = (
        expectation.coordinate_order == "LONLAT"
        and parsed is not None
        and expectation.srid is not None
        and parsed.srid != expectation.srid
        and coordinates_fit_order(wkt, "LATLON", expectation.bounds)
    )
    corrected_wkt = corrected_wkt_for_expectation(wkt, expectation, preserve_latlon_when_srid_mismatch)
    if not corrected_wkt:
        return None
    if looks_like_projected_coordinates(corrected_wkt) and expectation.srid is not None:
        source_srid = expectation.source_srid or 25830
        source_wkt = swap_coordinate_order(corrected_wkt) if expectation.source_order == "REVERSE" else corrected_wkt
        transformed = (
            f"ST_AsText(ST_Transform(ST_GeomFromText({sql_literal(source_wkt)}, "
            f"{source_srid}), {expectation.srid}))"
        )
        return f"CONCAT('SRID={expectation.srid};', {transformed})"
    value = f"SRID={expectation.srid};{corrected_wkt}" if expectation.srid is not None else corrected_wkt
    return sql_literal(value)


def build_native_geometry_update_entry(
    schema: str,
    table: str,
    geometry_column: str,
    row: dict[str, Any],
    id_column: str | None,
    expectation: GeometryExpectation,
) -> UpdateEntry | None:
    if not id_column or id_column not in row:
        return None
    actual_srid = row.get("__actual_srid_for_update")
    preserve_latlon_when_srid_mismatch = (
        expectation.coordinate_order == "LONLAT"
        and expectation.srid is not None
        and actual_srid != expectation.srid
        and coordinates_fit_order(row.get(geometry_column), "LATLON", expectation.bounds)
    )
    value_sql = geometry_value_sql_for_expectation(
        row.get(geometry_column),
        expectation,
        preserve_latlon_when_srid_mismatch,
    )
    if not value_sql:
        return None
    return UpdateEntry(
        schema=schema,
        table=table,
        geometry_column=geometry_column,
        id_column=id_column,
        id_value=row.get(id_column),
        value_sql=value_sql,
    )


def build_wkt_text_update_entry(
    schema: str,
    table: str,
    geometry_column: str,
    row: dict[str, Any],
    id_column: str | None,
    expectation: GeometryExpectation,
) -> UpdateEntry | None:
    if not id_column or id_column not in row:
        return None
    value_sql = wkt_text_value_sql_for_expectation(row.get(geometry_column), expectation)
    if not value_sql:
        return None
    return UpdateEntry(
        schema=schema,
        table=table,
        geometry_column=geometry_column,
        id_column=id_column,
        id_value=row.get(id_column),
        value_sql=value_sql,
    )


def build_combined_updates(update_entries: list[UpdateEntry], notes: list[str]) -> list[str]:
    grouped: dict[tuple[str, str, str, str], dict[str, UpdateEntry]] = {}
    for entry in update_entries:
        key = (entry.schema, entry.table, entry.geometry_column, entry.id_column)
        grouped.setdefault(key, {})[sql_literal(entry.id_value)] = entry

    statements = list(notes)
    if len(grouped) > 1:
        statements.append(
            "-- Hay varias tablas/columnas geometricas; MySQL requiere un UPDATE separado por cada tabla/columna."
        )

    for (schema, table, geometry_column, id_column), entries_by_id in grouped.items():
        entries = list(entries_by_id.values())
        id_sql_values = [sql_literal(entry.id_value) for entry in entries]
        case_lines = [
            f"    WHEN {sql_literal(entry.id_value)} THEN {entry.value_sql}"
            for entry in entries
        ]
        statements.append(
            "\n".join(
                [
                    f"UPDATE {out_table(schema, table)}",
                    f"SET {out_ident(geometry_column)} = CASE {out_ident(id_column)}",
                    *case_lines,
                    f"    ELSE {out_ident(geometry_column)}",
                    "END",
                    f"WHERE {out_ident(id_column)} IN ({', '.join(id_sql_values)});",
                ]
            )
        )

    return statements


def check_native_geometry_column(
    connection: pymysql.connections.Connection,
    schema: str,
    table: str,
    column: str,
    columns: list[dict[str, Any]],
    id_column: str | None,
    expectation: GeometryExpectation,
    emit_line: Callable[[str], None],
    add_update: Callable[[UpdateEntry], None],
    add_update_note: Callable[[str], None],
) -> int:
    column_names = [str(item["COLUMN_NAME"]) for item in columns]
    select_parts = build_select_parts(columns)
    sql = (
        f"SELECT ST_GeometryType({q_ident(column)}) AS __geom_format, "
        f"ST_SRID({q_ident(column)}) AS __geom_srid, "
        f"{', '.join(select_parts)} "
        f"FROM {q_table(schema, table)} "
        f"WHERE {q_ident(column)} IS NOT NULL"
    )
    total = 0
    with connection.cursor() as cursor:
        cursor.execute(sql)
        for row in cursor:
            actual_format = normalize_db_geometry_type(row.pop("__geom_format", None)) or "DESCONOCIDO"
            actual_srid = row.pop("__geom_srid", None)
            reasons = []
            if actual_format not in expectation.geometry_types:
                reasons.append("tipo")
            if expectation.srid is not None and actual_srid != expectation.srid:
                reasons.append("srid")
            suppress_coordinate_reason = (
                expectation.coordinate_order == "LONLAT"
                and expectation.srid is not None
                and actual_srid != expectation.srid
                and coordinates_fit_order(row.get(column), "LATLON", expectation.bounds)
            )
            if not suppress_coordinate_reason:
                reasons.extend(coordinate_errors(row.get(column), expectation))
            if not reasons:
                continue
            record = format_record(row, column_names)
            reason_text = " [" + "; ".join(reasons) + "]"
            emit_line(
                f"FORMATO: {format_geometry_label(actual_format, actual_srid)}{reason_text} "
                f"({schema}.{table}) {record}"
            )
            row["__actual_srid_for_update"] = actual_srid
            update_entry = build_native_geometry_update_entry(
                schema=schema,
                table=table,
                geometry_column=column,
                row=row,
                id_column=id_column,
                expectation=expectation,
            )
            if update_entry:
                add_update(update_entry)
            else:
                add_update_note(
                    f"-- No se pudo generar UPDATE para {schema}.{table}.{column}: falta id o WKT valido."
                )
            total += 1
    return total


def check_wkt_text_column(
    connection: pymysql.connections.Connection,
    schema: str,
    table: str,
    column: str,
    columns: list[dict[str, Any]],
    id_column: str | None,
    expectation: GeometryExpectation,
    emit_line: Callable[[str], None],
    add_update: Callable[[UpdateEntry], None],
    add_update_note: Callable[[str], None],
) -> int:
    column_names = [str(item["COLUMN_NAME"]) for item in columns]
    select_parts = build_select_parts(columns)
    sql = (
        f"SELECT {', '.join(select_parts)} "
        f"FROM {q_table(schema, table)} "
        f"WHERE {q_ident(column)} IS NOT NULL AND TRIM({q_ident(column)}) <> ''"
    )
    total = 0
    with connection.cursor() as cursor:
        cursor.execute(sql)
        for row in cursor:
            actual = parse_geometry_text(row.get(column))
            actual_format = actual.geometry_type if actual else "NO_RECONOCIDO"
            actual_srid = actual.srid if actual else None
            reasons = []
            if actual_format not in expectation.geometry_types:
                reasons.append("tipo")
            if expectation.srid is not None and actual_srid != expectation.srid:
                reasons.append("srid")
            reasons.extend(coordinate_errors(row.get(column), expectation))
            if not reasons:
                continue
            record = format_record(row, column_names)
            reason_text = " [" + "; ".join(reasons) + "]"
            emit_line(
                f"FORMATO: {format_geometry_label(actual_format, actual_srid)}{reason_text} "
                f"({schema}.{table}) {record}"
            )
            update_entry = build_wkt_text_update_entry(
                schema=schema,
                table=table,
                geometry_column=column,
                row=row,
                id_column=id_column,
                expectation=expectation,
            )
            if update_entry:
                add_update(update_entry)
            else:
                add_update_note(
                    f"-- No se pudo generar UPDATE para {schema}.{table}.{column}: falta id o WKT valido."
                )
            total += 1
    return total


def comprobar_geometrias(
    env_file: str,
    database_override: str,
    expected_format_input: str,
    id_column_input: str,
    emit_line: Callable[[str], None],
    emit_update: Callable[[str], None],
    emit_status: Callable[[str], None],
) -> tuple[int, int, int]:
    expectation = parse_expected_format(expected_format_input)
    env = load_connection_env(env_file)
    databases = resolve_databases(env, database_override)

    total_tables = 0
    total_geometry_columns = 0
    total_mismatches = 0
    update_entries: list[UpdateEntry] = []
    update_notes: list[str] = []

    for database_index, database in enumerate(databases, start=1):
        connection: pymysql.connections.Connection | None = None
        temp_pem: str | None = None
        try:
            emit_status(f"Conectando a {database} ({database_index}/{len(databases)})...")
            connection, temp_pem = connect_mysql(env, database)
            tables = fetch_tables(connection, database)
            database_tables = len(tables)
            total_tables += database_tables
            emit_status(f"Conectado a {database}. Tablas encontradas: {database_tables}.")

            for index, table in enumerate(tables, start=1):
                emit_status(
                    f"Revisando {database}.{table} ({index}/{database_tables}, "
                    f"BBDD {database_index}/{len(databases)})..."
                )
                columns = fetch_columns(connection, database, table)
                native_geometry_columns = [
                    str(column["COLUMN_NAME"])
                    for column in columns
                    if str(column["DATA_TYPE"]).lower() in GEOMETRY_TYPES
                ]
                wkt_text_columns = sorted(
                    detect_wkt_text_columns(connection, database, table, columns) - set(native_geometry_columns)
                )
                geometry_columns = native_geometry_columns + wkt_text_columns
                if not geometry_columns:
                    continue

                id_column = choose_id_column(columns, id_column_input)
                if id_column is None:
                    update_notes.append(
                        f"-- No se generaran UPDATE para {database}.{table}: "
                        f"no existe la columna ID indicada ({id_column_input or 'AUTO'})."
                    )

                total_geometry_columns += len(geometry_columns)
                for column in native_geometry_columns:
                    total_mismatches += check_native_geometry_column(
                        connection=connection,
                        schema=database,
                        table=table,
                        column=column,
                        columns=columns,
                        id_column=id_column,
                        expectation=expectation,
                        emit_line=emit_line,
                        add_update=update_entries.append,
                        add_update_note=update_notes.append,
                    )
                for column in wkt_text_columns:
                    total_mismatches += check_wkt_text_column(
                        connection=connection,
                        schema=database,
                        table=table,
                        column=column,
                        columns=columns,
                        id_column=id_column,
                        expectation=expectation,
                        emit_line=emit_line,
                        add_update=update_entries.append,
                        add_update_note=update_notes.append,
                    )
        finally:
            if connection is not None:
                connection.close()
            if temp_pem:
                try:
                    os.unlink(temp_pem)
                except OSError:
                    pass

    combined_updates = build_combined_updates(update_entries, update_notes)
    if combined_updates:
        for statement in combined_updates:
            emit_update(statement)
    else:
        emit_update("-- No hay UPDATE que generar.")

    emit_status(
        f"Finalizado. BBDD: {len(databases)}. Tablas: {total_tables}. "
        f"Columnas geometricas: {total_geometry_columns}. "
        f"Registros con discrepancias: {total_mismatches}."
    )
    return total_tables, total_geometry_columns, total_mismatches


def comprobar_nodos_sin_parcela(
    env_file: str,
    database_override: str,
    emit_line: Callable[[str], None],
    emit_status: Callable[[str], None],
) -> int:
    env = load_connection_env(env_file)
    database = resolve_database(env, database_override)

    connection: pymysql.connections.Connection | None = None
    temp_pem: str | None = None
    try:
        connection, temp_pem = connect_mysql(env, database)
        emit_status(f"Conectado a {database}. Revisando ge_nodos contra ge_parcelas...")

        for table in ("ge_nodos", "ge_parcelas"):
            if not table_exists(connection, database, table):
                raise ValueError(f"No existe la tabla {database}.{table}.")

        nodos_columns = fetch_columns(connection, database, "ge_nodos")
        parcelas_columns = fetch_columns(connection, database, "ge_parcelas")
        nodos_column_names = [str(column["COLUMN_NAME"]) for column in nodos_columns]
        parcelas_column_names = [str(column["COLUMN_NAME"]) for column in parcelas_columns]

        if "idParcela" not in nodos_column_names:
            raise ValueError(f"La tabla {database}.ge_nodos no tiene columna idParcela.")
        if "idParcela" not in parcelas_column_names:
            raise ValueError(f"La tabla {database}.ge_parcelas no tiene columna idParcela.")

        sql = (
            f"SELECT {', '.join(build_qualified_select_parts('n', nodos_columns))} "
            f"FROM {q_table(database, 'ge_nodos')} AS {q_ident('n')} "
            f"LEFT JOIN {q_table(database, 'ge_parcelas')} AS {q_ident('p')} "
            f"ON {q_ident('p')}.{q_ident('idParcela')} = {q_ident('n')}.{q_ident('idParcela')} "
            f"WHERE {q_ident('p')}.{q_ident('idParcela')} IS NULL "
            f"ORDER BY {q_ident('n')}.{q_ident('idParcela')}"
        )

        total = 0
        with connection.cursor() as cursor:
            cursor.execute(sql)
            for row in cursor:
                emit_line(format_record(dict(row), nodos_column_names))
                total += 1

        if total == 0:
            emit_line("No se encontraron registros en ge_nodos con idParcela inexistente en ge_parcelas.")
        emit_status(f"Finalizado. ge_nodos sin parcela valida: {total}.")
        return total
    finally:
        if connection is not None:
            connection.close()
        if temp_pem:
            try:
                os.unlink(temp_pem)
            except OSError:
                pass


class GeometryCheckerApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Comprobaciones")
        self.root.geometry("1180x720")

        self.config = load_config()
        default_expected_format = (
            "SRID=4326; SOURCE_SRID=25830; SOURCE_ORDER=REVERSE; "
            "MULTIPOLYGON|POINT|LINESTRING; LONLAT; BOUNDS=35,44,-10,5"
        )
        self.env_var = tk.StringVar(value=str(self.config.get(CONFIG_ENV_KEY) or self.default_env_path()))
        self.database_var = tk.StringVar(value=self.saved_database_text())
        self.expected_format_var = tk.StringVar(
            value=str(self.config.get(CONFIG_EXPECTED_FORMAT_KEY) or default_expected_format)
        )
        self.id_column_var = tk.StringVar(value=str(self.config.get(CONFIG_ID_COLUMN_KEY) or "AUTO"))
        self.shp_old_var = tk.StringVar(value=str(self.config.get(CONFIG_SHP_OLD_KEY) or ""))
        self.shp_new_var = tk.StringVar(value=str(self.config.get(CONFIG_SHP_NEW_KEY) or ""))
        self.shp_refcat_var = tk.StringVar(value=str(self.config.get(CONFIG_SHP_REFCAT_KEY) or "REFCAT"))
        self.shp_tolerance_var = tk.StringVar(value=str(self.config.get(CONFIG_SHP_TOLERANCE_KEY) or "0.0000001"))
        self.status_var = tk.StringVar(
            value=(
                "Ejemplo: SRID=4326; SOURCE_SRID=25830; SOURCE_ORDER=REVERSE; "
                "MULTIPOLYGON|POINT|LINESTRING; LONLAT; BOUNDS=35,44,-10,5"
            )
        )
        self.running = False

        self.build_ui()
        if not self.database_var.get().strip():
            self.load_database_from_env()

    def saved_database_text(self) -> str:
        value = self.config.get(CONFIG_DATABASES_KEY)
        if isinstance(value, list):
            databases = []
            for item in value:
                database = str(item).strip()
                if database and IDENT_RE.fullmatch(database):
                    databases.append(database)
            return format_database_list(databases)
        if isinstance(value, str):
            try:
                return format_database_list(parse_database_list(value))
            except ValueError:
                return value.strip()
        return ""

    def default_env_path(self) -> str:
        script_dir = Path(__file__).resolve().parents[3] / "Sincronizar Tabla"
        candidates = [
            script_dir / ".env",
            script_dir / ".env prueba",
            script_dir / ".env prod",
            script_dir.parent / ".env",
        ]
        for path in candidates:
            if path.is_file():
                return str(path)
        return ""

    def build_ui(self) -> None:
        main = ttk.Frame(self.root, padding=12)
        main.pack(fill=tk.BOTH, expand=True)

        form = ttk.Frame(main)
        form.pack(fill=tk.X)
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text=".env").grid(row=0, column=0, sticky=tk.W, padx=(0, 8), pady=4)
        ttk.Entry(form, textvariable=self.env_var).grid(row=0, column=1, sticky=tk.EW, pady=4)
        ttk.Button(form, text="Seleccionar", command=self.select_env).grid(row=0, column=2, padx=(8, 0), pady=4)

        ttk.Label(form, text="BBDD").grid(row=1, column=0, sticky=tk.W, padx=(0, 8), pady=4)
        ttk.Entry(form, textvariable=self.database_var, width=32).grid(row=1, column=1, sticky=tk.W, pady=4)
        ttk.Button(form, text="Editar lista", command=self.edit_database_list).grid(
            row=1, column=2, padx=(8, 0), pady=4
        )
        ttk.Button(form, text="Leer del .env", command=self.load_database_from_env).grid(
            row=1, column=3, padx=(8, 0), pady=4
        )

        ttk.Label(form, text="Formato correcto").grid(row=2, column=0, sticky=tk.W, padx=(0, 8), pady=4)
        ttk.Entry(form, textvariable=self.expected_format_var, width=72).grid(row=2, column=1, sticky=tk.W, pady=4)

        ttk.Label(form, text="Columna ID").grid(row=3, column=0, sticky=tk.W, padx=(0, 8), pady=4)
        ttk.Entry(form, textvariable=self.id_column_var, width=32).grid(row=3, column=1, sticky=tk.W, pady=4)

        ttk.Label(main, textvariable=self.status_var).pack(anchor=tk.W, pady=(10, 4))

        self.notebook = ttk.Notebook(main)
        self.notebook.pack(fill=tk.BOTH, expand=True)

        geometries_tab = ttk.Frame(self.notebook, padding=(0, 10, 0, 0))
        nodos_tab = ttk.Frame(self.notebook, padding=(0, 10, 0, 0))
        shp_tab = ttk.Frame(self.notebook, padding=(0, 10, 0, 0))
        self.notebook.add(geometries_tab, text="Geometrias")
        self.notebook.add(nodos_tab, text="Nodos sin parcela")
        self.notebook.add(shp_tab, text="SHP vs SHP")

        actions = ttk.Frame(geometries_tab)
        actions.pack(fill=tk.X, pady=(10, 6))
        self.run_button = ttk.Button(actions, text="Comprobar", command=self.start_check)
        self.run_button.pack(side=tk.LEFT)
        ttk.Button(actions, text="Limpiar", command=self.clear_output).pack(side=tk.LEFT, padx=(8, 0))

        ttk.Label(geometries_tab, text="Registros con discrepancias").pack(anchor=tk.W)
        self.output = ScrolledText(geometries_tab, wrap=tk.NONE, height=16)
        self.output.pack(fill=tk.BOTH, expand=True)

        x_scroll = ttk.Scrollbar(geometries_tab, orient=tk.HORIZONTAL, command=self.output.xview)
        x_scroll.pack(fill=tk.X)
        self.output.configure(xscrollcommand=x_scroll.set)

        ttk.Label(geometries_tab, text="Sentencias UPDATE").pack(anchor=tk.W, pady=(8, 0))
        self.update_output = ScrolledText(geometries_tab, wrap=tk.NONE, height=10)
        self.update_output.pack(fill=tk.BOTH, expand=True)

        update_x_scroll = ttk.Scrollbar(geometries_tab, orient=tk.HORIZONTAL, command=self.update_output.xview)
        update_x_scroll.pack(fill=tk.X)
        self.update_output.configure(xscrollcommand=update_x_scroll.set)

        nodos_actions = ttk.Frame(nodos_tab)
        nodos_actions.pack(fill=tk.X, pady=(10, 6))
        self.nodos_run_button = ttk.Button(
            nodos_actions,
            text="Comprobar nodos",
            command=self.start_nodos_check,
        )
        self.nodos_run_button.pack(side=tk.LEFT)
        ttk.Button(nodos_actions, text="Limpiar", command=self.clear_nodos_output).pack(side=tk.LEFT, padx=(8, 0))

        ttk.Label(nodos_tab, text="Registros de ge_nodos sin idParcela en ge_parcelas").pack(anchor=tk.W)
        self.nodos_output = ScrolledText(nodos_tab, wrap=tk.NONE, height=24)
        self.nodos_output.pack(fill=tk.BOTH, expand=True)

        nodos_x_scroll = ttk.Scrollbar(nodos_tab, orient=tk.HORIZONTAL, command=self.nodos_output.xview)
        nodos_x_scroll.pack(fill=tk.X)
        self.nodos_output.configure(xscrollcommand=nodos_x_scroll.set)

        shp_form = ttk.Frame(shp_tab)
        shp_form.pack(fill=tk.X, pady=(0, 8))
        shp_form.columnconfigure(1, weight=1)
        ttk.Label(shp_form, text="SHP anterior").grid(row=0, column=0, sticky=tk.W, padx=(0, 8), pady=4)
        ttk.Entry(shp_form, textvariable=self.shp_old_var).grid(row=0, column=1, sticky=tk.EW, pady=4)
        ttk.Button(shp_form, text="Seleccionar", command=lambda: self.select_shp(self.shp_old_var)).grid(
            row=0, column=2, padx=(8, 0), pady=4
        )

        ttk.Label(shp_form, text="SHP nuevo").grid(row=1, column=0, sticky=tk.W, padx=(0, 8), pady=4)
        ttk.Entry(shp_form, textvariable=self.shp_new_var).grid(row=1, column=1, sticky=tk.EW, pady=4)
        ttk.Button(shp_form, text="Seleccionar", command=lambda: self.select_shp(self.shp_new_var)).grid(
            row=1, column=2, padx=(8, 0), pady=4
        )

        options = ttk.Frame(shp_tab)
        options.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(options, text="Campo REFCAT").pack(side=tk.LEFT)
        ttk.Entry(options, textvariable=self.shp_refcat_var, width=16).pack(side=tk.LEFT, padx=(8, 16))
        ttk.Label(options, text="Tolerancia grados").pack(side=tk.LEFT)
        ttk.Entry(options, textvariable=self.shp_tolerance_var, width=14).pack(side=tk.LEFT, padx=(8, 16))
        self.shp_run_button = ttk.Button(options, text="Comparar y abrir mapa", command=self.start_shp_compare)
        self.shp_run_button.pack(side=tk.LEFT)
        ttk.Button(options, text="Limpiar", command=self.clear_shp_output).pack(side=tk.LEFT, padx=(8, 0))

        ttk.Label(shp_tab, text="Resumen SHP vs SHP").pack(anchor=tk.W)
        self.shp_output = ScrolledText(shp_tab, wrap=tk.NONE, height=24)
        self.shp_output.pack(fill=tk.BOTH, expand=True)
        shp_x_scroll = ttk.Scrollbar(shp_tab, orient=tk.HORIZONTAL, command=self.shp_output.xview)
        shp_x_scroll.pack(fill=tk.X)
        self.shp_output.configure(xscrollcommand=shp_x_scroll.set)

    def select_env(self) -> None:
        initial_dir = str(Path(self.env_var.get()).expanduser().parent) if self.env_var.get() else str(Path.cwd())
        path = filedialog.askopenfilename(
            title="Selecciona archivo .env",
            initialdir=initial_dir,
            filetypes=[("Archivos env", ("*.env*", ".env*")), ("Todos los archivos", "*.*")],
        )
        if path:
            self.env_var.set(path)
            self.load_database_from_env()

    def select_shp(self, target_var: tk.StringVar) -> None:
        current = Path(target_var.get()).expanduser() if target_var.get() else Path.cwd()
        initial_dir = str(current.parent if current.is_file() else current)
        path = filedialog.askopenfilename(
            title="Selecciona shapefile",
            initialdir=initial_dir,
            filetypes=[("Shapefile", "*.shp *.SHP"), ("Todos los archivos", "*.*")],
        )
        if path:
            target_var.set(path)
            self.save_shp_preferences()

    def load_database_from_env(self) -> None:
        env_path = self.env_var.get().strip()
        if not env_path:
            return
        try:
            env = dict(dotenv_values(env_path))
        except Exception:
            return
        database = str(env.get("AZURE_MYSQL_DATABASE_HS_IS") or env.get("AZURE_MYSQL_DATABASE") or "").strip()
        if database:
            self.database_var.set(database)

    def edit_database_list(self) -> None:
        dialog = tk.Toplevel(self.root)
        dialog.title("Lista de BBDD")
        dialog.transient(self.root)
        dialog.grab_set()

        ttk.Label(dialog, text="Una base de datos por linea o separadas por coma/punto y coma.").pack(
            anchor=tk.W, padx=12, pady=(12, 4)
        )
        text = ScrolledText(dialog, wrap=tk.WORD, width=56, height=12)
        text.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 8))
        try:
            current_databases = parse_database_list(self.database_var.get())
        except ValueError:
            current_databases = []
        text.insert("1.0", "\n".join(current_databases) if current_databases else self.database_var.get())

        buttons = ttk.Frame(dialog)
        buttons.pack(fill=tk.X, padx=12, pady=(0, 12))

        def accept() -> None:
            try:
                databases = parse_database_list(text.get("1.0", tk.END))
            except ValueError as exc:
                messagebox.showerror("BBDD invalida", str(exc), parent=dialog)
                return
            self.database_var.set(format_database_list(databases))
            self.save_preferences()
            dialog.destroy()

        ttk.Button(buttons, text="Guardar", command=accept).pack(side=tk.RIGHT)
        ttk.Button(buttons, text="Cancelar", command=dialog.destroy).pack(side=tk.RIGHT, padx=(0, 8))

        dialog.geometry("+%d+%d" % (self.root.winfo_rootx() + 80, self.root.winfo_rooty() + 80))
        text.focus_set()

    def save_preferences(self) -> None:
        save_config_values(
            **{
                CONFIG_ENV_KEY: self.env_var.get().strip(),
                CONFIG_DATABASES_KEY: parse_database_list(self.database_var.get()),
                CONFIG_EXPECTED_FORMAT_KEY: self.expected_format_var.get().strip(),
                CONFIG_ID_COLUMN_KEY: self.id_column_var.get().strip(),
                CONFIG_SHP_OLD_KEY: self.shp_old_var.get().strip(),
                CONFIG_SHP_NEW_KEY: self.shp_new_var.get().strip(),
                CONFIG_SHP_REFCAT_KEY: self.shp_refcat_var.get().strip(),
                CONFIG_SHP_TOLERANCE_KEY: self.shp_tolerance_var.get().strip(),
            }
        )

    def save_shp_preferences(self) -> None:
        save_config_values(
            **{
                CONFIG_SHP_OLD_KEY: self.shp_old_var.get().strip(),
                CONFIG_SHP_NEW_KEY: self.shp_new_var.get().strip(),
                CONFIG_SHP_REFCAT_KEY: self.shp_refcat_var.get().strip(),
                CONFIG_SHP_TOLERANCE_KEY: self.shp_tolerance_var.get().strip(),
            }
        )

    def clear_output(self) -> None:
        self.output.delete("1.0", tk.END)
        self.update_output.delete("1.0", tk.END)

    def clear_nodos_output(self) -> None:
        self.nodos_output.delete("1.0", tk.END)

    def clear_shp_output(self) -> None:
        self.shp_output.delete("1.0", tk.END)

    def append_line(self, line: str) -> None:
        self.root.after(0, self._append_line_ui, line)

    def _append_line_ui(self, line: str) -> None:
        self.output.insert(tk.END, line + "\n")
        self.output.see(tk.END)

    def append_update(self, line: str) -> None:
        self.root.after(0, self._append_update_ui, line)

    def _append_update_ui(self, line: str) -> None:
        self.update_output.insert(tk.END, line + "\n")
        self.update_output.see(tk.END)

    def append_nodos_line(self, line: str) -> None:
        self.root.after(0, self._append_nodos_line_ui, line)

    def _append_nodos_line_ui(self, line: str) -> None:
        self.nodos_output.insert(tk.END, line + "\n")
        self.nodos_output.see(tk.END)

    def append_shp_line(self, line: str) -> None:
        self.root.after(0, self._append_shp_line_ui, line)

    def _append_shp_line_ui(self, line: str) -> None:
        self.shp_output.insert(tk.END, line + "\n")
        self.shp_output.see(tk.END)

    def set_status(self, text: str) -> None:
        self.root.after(0, self.status_var.set, text)

    def start_check(self) -> None:
        if self.running:
            return
        try:
            self.save_preferences()
        except Exception as exc:
            messagebox.showerror("Error", f"No se pudo guardar la configuracion:\n{exc}")
            return
        self.clear_output()
        self.running = True
        self._set_buttons_state(tk.DISABLED)
        self.status_var.set("Iniciando comprobacion...")

        thread = threading.Thread(target=self._run_check_thread, daemon=True)
        thread.start()

    def start_nodos_check(self) -> None:
        if self.running:
            return
        self.clear_nodos_output()
        self.running = True
        self._set_buttons_state(tk.DISABLED)
        self.status_var.set("Iniciando comprobacion de nodos...")

        thread = threading.Thread(target=self._run_nodos_check_thread, daemon=True)
        thread.start()

    def start_shp_compare(self) -> None:
        if self.running:
            return
        try:
            self.save_shp_preferences()
        except Exception as exc:
            messagebox.showerror("Error", f"No se pudo guardar la configuracion SHP:\n{exc}")
            return
        self.clear_shp_output()
        self.running = True
        self._set_buttons_state(tk.DISABLED)
        self.status_var.set("Comparando shapefiles...")

        thread = threading.Thread(target=self._run_shp_compare_thread, daemon=True)
        thread.start()

    def _run_check_thread(self) -> None:
        try:
            comprobar_geometrias(
                env_file=self.env_var.get().strip(),
                database_override=self.database_var.get().strip(),
                expected_format_input=self.expected_format_var.get().strip(),
                id_column_input=self.id_column_var.get().strip(),
                emit_line=self.append_line,
                emit_update=self.append_update,
                emit_status=self.set_status,
            )
        except Exception as exc:
            details = traceback.format_exc()
            self.root.after(0, messagebox.showerror, "Error", f"{exc}\n\n{details}")
            self.set_status("Error durante la comprobacion.")
        finally:
            self.root.after(0, self._finish_run)

    def _run_nodos_check_thread(self) -> None:
        try:
            comprobar_nodos_sin_parcela(
                env_file=self.env_var.get().strip(),
                database_override=self.database_var.get().strip(),
                emit_line=self.append_nodos_line,
                emit_status=self.set_status,
            )
        except Exception as exc:
            details = traceback.format_exc()
            self.root.after(0, messagebox.showerror, "Error", f"{exc}\n\n{details}")
            self.set_status("Error durante la comprobacion de nodos.")
        finally:
            self.root.after(0, self._finish_run)

    def _run_shp_compare_thread(self) -> None:
        try:
            result = compare_shp_files(
                old_shp_input=self.shp_old_var.get().strip(),
                new_shp_input=self.shp_new_var.get().strip(),
                refcat_field=self.shp_refcat_var.get().strip(),
                tolerance_input=self.shp_tolerance_var.get().strip(),
            )
            self.append_shp_line(f"SHP anterior: {result.old_path}")
            self.append_shp_line(f"SHP nuevo: {result.new_path}")
            self.append_shp_line(f"Registros anterior: {result.old_count}")
            self.append_shp_line(f"Registros nuevo: {result.new_count}")
            self.append_shp_line(f"REFCAT sin cambio geometrico: {result.unchanged_count}")
            self.append_shp_line(f"Parcelas con geometria cambiada/ajustada: {len(result.changed)}")
            self.append_shp_line(f"REFCAT eliminados: {len(result.deleted)}")
            self.append_shp_line(f"REFCAT nuevos: {len(result.added)}")
            if result.old_duplicates:
                self.append_shp_line(
                    f"REFCAT duplicados en anterior ({len(result.old_duplicates)}): "
                    + ", ".join(result.old_duplicates[:50])
                )
            if result.new_duplicates:
                self.append_shp_line(
                    f"REFCAT duplicados en nuevo ({len(result.new_duplicates)}): "
                    + ", ".join(result.new_duplicates[:50])
                )
            if result.changed:
                self.append_shp_line("")
                self.append_shp_line("Geometrias cambiadas:")
                for old_parcel, _new_parcel in result.changed[:200]:
                    self.append_shp_line(f"  {old_parcel.refcat}")
                if len(result.changed) > 200:
                    self.append_shp_line(f"  ... {len(result.changed) - 200} mas")
            if result.deleted:
                self.append_shp_line("")
                self.append_shp_line("REFCAT eliminados:")
                for parcel in result.deleted[:200]:
                    self.append_shp_line(f"  {parcel.refcat}")
                if len(result.deleted) > 200:
                    self.append_shp_line(f"  ... {len(result.deleted) - 200} mas")
            if result.added:
                self.append_shp_line("")
                self.append_shp_line("REFCAT nuevos:")
                for parcel in result.added[:200]:
                    self.append_shp_line(f"  {parcel.refcat}")
                if len(result.added) > 200:
                    self.append_shp_line(f"  ... {len(result.added) - 200} mas")
            self.append_shp_line("")
            self.append_shp_line(f"Mapa generado: {result.map_path}")
            webbrowser.open(result.map_path.as_uri())
            self.set_status(f"SHP vs SHP finalizado. Mapa: {result.map_path}")
        except Exception as exc:
            details = traceback.format_exc()
            self.root.after(0, messagebox.showerror, "Error", f"{exc}\n\n{details}")
            self.set_status("Error durante SHP vs SHP.")
        finally:
            self.root.after(0, self._finish_run)

    def _set_buttons_state(self, state: str) -> None:
        self.run_button.configure(state=state)
        self.nodos_run_button.configure(state=state)
        self.shp_run_button.configure(state=state)

    def _finish_run(self) -> None:
        self.running = False
        self._set_buttons_state(tk.NORMAL)


def main() -> None:
    root = tk.Tk()
    GeometryCheckerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
