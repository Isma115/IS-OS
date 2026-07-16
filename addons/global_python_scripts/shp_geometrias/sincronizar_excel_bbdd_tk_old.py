#!/usr/bin/env python3
"""Generador SQL de sincronizacion Excel -> BBDD con interfaz Tkinter."""

from __future__ import annotations

import os
import re
import ssl
import tempfile
import time
import threading
import traceback
import unicodedata
import tkinter as tk
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

import openpyxl
import pymysql
from dotenv import dotenv_values

DB_NAME_PATTERN = re.compile(r"^hidrasmart_is_b[0-9]+$", re.IGNORECASE)
IDENT_RE = re.compile(r"^[A-Za-z0-9_]+$")
CATASTRO_DNPRC_URL = (
    "https://ovc.catastro.meh.es/OVCServWeb/OVCWcfCallejero/"
    "COVCCallejero.svc/rest/Consulta_DNPRC"
)
CATASTRO_DNPPP_CODIGOS_URL = (
    "https://ovc.catastro.meh.es/ovcservweb/OVCSWLocalizacionRC/"
    "OVCCallejeroCodigos.asmx/Consulta_DNPPP_Codigos"
)
CATASTRO_WFS_CP_URL = "https://ovc.catastro.meh.es/INSPIRE/wfsCP.aspx"


@dataclass
class ParcelaRow:
    refcat: str
    area: float | None
    fecha_alta: str | None
    fecha_baja: str | None
    sector_num: int | None
    sector: str | None
    paraje: str | None
    termino_municipal: str | None
    poligono: int | None
    parcela: int | None
    geometry_wkt: str | None


@dataclass
class PoligonoCultivoSourceRow:
    refcat_poligono: str
    parent_refcat: str
    sector_num: int | None
    fecha_alta: str | None
    fecha_baja: str | None
    dimension_ha: float | None
    poligono_cat: str | None
    cultivo_aprovechamiento: str | None
    geometry_wkt: str | None


@dataclass(frozen=True)
class AwClienteSyncRow:
    id_cliente: int
    nombre: str
    apellidos: str | None
    dni: str
    telefono: str | None
    segundo_telefono: str | None
    movil: str | None
    email: str | None
    dir_codigo_postal: int
    dir_localidad: str
    dir_numero: int
    dir_tipo: str
    dir_nombre: str
    dir_bloque: str | None
    dir_escalera: str | None
    dir_piso: str | None
    sat: int
    id_contable: int | None
    forma_pago: str | None
    cuenta_corriente: str | None
    grupos_gestion: str | None
    comentarios: str | None
    votos: int


@dataclass(frozen=True)
class CatastroParcelGeometry:
    geometry_wkt: str
    fecha_alta: str | None


AW_CLIENTES_EXCEL_HEADER_ALIASES = {
    "id_cliente": ("numero de usuario", "n usuario", "n de usuario", "idcliente", "id cliente"),
    "nombre": ("nombre",),
    "apellidos": ("apellidos",),
    "direccion": ("direccion",),
    "poblacion": ("poblacion", "localidad"),
    "cp": ("cp", "codigo postal"),
    "telefono": ("telefono",),
    "segundo_telefono": ("segundo telefono", "telefono 2"),
    "movil": ("movil", "celular"),
    "email": ("email", "correo"),
    "nif": ("nif", "dni"),
    "votos": ("votos",),
    "comentarios": ("comentarios", "observaciones"),
    "sat": ("sat",),
    "id_contable": ("identificador contable", "id contable"),
    "forma_pago": ("forma de pago",),
    "cuenta_corriente": ("cuenta corriente",),
    "grupos_gestion": ("grupos gestion",),
}

AW_CLIENTES_STREET_TYPES = {
    "C": "CALLE",
    "C.": "CALLE",
    "C/": "CALLE",
    "CALLE": "CALLE",
    "CL": "CALLE",
    "AV": "AVENIDA",
    "AV.": "AVENIDA",
    "AVDA": "AVENIDA",
    "AVDA.": "AVENIDA",
    "AVENIDA": "AVENIDA",
    "PL": "PLAZA",
    "PZA": "PLAZA",
    "PLAZA": "PLAZA",
    "PASEO": "PASEO",
    "PS": "PASEO",
    "PSO": "PASEO",
    "CM": "CAMINO",
    "CMNO": "CAMINO",
    "CAMINO": "CAMINO",
    "CTRA": "CARRETERA",
    "CRTA": "CARRETERA",
    "CARRETERA": "CARRETERA",
    "RONDA": "RONDA",
    "TRAVESIA": "TRAVESIA",
    "TRVA": "TRAVESIA",
    "BARRIO": "BARRIO",
    "APARTADO": "APARTADO",
    "APDO": "APARTADO",
    "PASEJE": "PASAJE",
    "PASAJE": "PASAJE",
}


def normalize_refcat(value: Any) -> str:
    return "".join(ch for ch in str(value or "").strip().upper() if ch.isalnum())


def normalize_subparcela(value: Any) -> str:
    txt = normalize_refcat(value)
    if not txt:
        return ""
    txt = txt.lstrip("0")
    if not txt or set(txt) == {"0"}:
        return ""
    return txt


def normalize_sector(value: Any) -> int | None:
    if value is None:
        return None
    txt = str(value).strip().replace(",", ".")
    if not txt:
        return None
    try:
        numeric = float(txt)
    except ValueError:
        return None
    if not numeric.is_integer():
        return None
    return int(numeric)


def normalize_float(value: Any) -> float | None:
    if value is None:
        return None
    txt = str(value).strip().replace(",", ".")
    if not txt:
        return None
    try:
        return float(txt)
    except ValueError:
        return None


def to_hectares(area_m2: float | None) -> float | None:
    if area_m2 is None:
        return None
    return area_m2 / 10000.0


def normalize_date(value: Any) -> str | None:
    txt = str(value or "").strip()
    if not txt or txt in {"0", "99999999"}:
        return None
    if len(txt) == 8 and txt.isdigit():
        return f"{txt[0:4]}-{txt[4:6]}-{txt[6:8]}"
    return txt


def normalize_termino_municipal(value: Any) -> str | None:
    return "ARGAMASILLA DE ALBA"


def normalize_int(value: Any) -> int | None:
    if value is None:
        return None
    txt = "".join(ch for ch in str(value).strip() if ch.isdigit())
    if not txt:
        return None
    return int(txt)


def clean_text(value: Any) -> str:
    return " ".join(str(value or "").strip().split())


def clean_client_text(value: Any) -> str | None:
    if value is None:
        return None
    text = str(value).replace("_x000D_", " ").strip()
    if not text:
        return None
    return re.sub(r"\s+", " ", text)


def normalize_excel_header(value: Any) -> str:
    text = clean_client_text(value) or ""
    normalized = unicodedata.normalize("NFKD", text)
    without_marks = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", " ", without_marks.lower()).strip()


def normalize_phone(value: Any) -> str | None:
    text = clean_client_text(value)
    if text is None:
        return None
    if re.fullmatch(r"\d+(?:\.0+)?", text):
        return text.split(".", 1)[0]
    return text


def to_int_with_default(value: Any, default: int | None) -> int | None:
    parsed = normalize_int(value)
    if parsed is None:
        return default
    return parsed


def split_aw_client_address(address_raw: Any) -> dict[str, Any]:
    address = clean_client_text(address_raw) or "SIN DIRECCION"
    upper = address.upper()

    left, right = upper, ""
    if "," in upper:
        left, right = [chunk.strip() for chunk in upper.split(",", 1)]

    left_parts = left.split()
    first = re.sub(r"[^A-Z/.]", "", left_parts[0]) if left_parts else ""
    street_type = AW_CLIENTES_STREET_TYPES.get(first, "CALLE")

    if first in AW_CLIENTES_STREET_TYPES and len(left_parts) > 1:
        street_name = " ".join(left_parts[1:])
    else:
        street_name = left

    number_source = f"{right} {upper}".strip()
    number_match = re.search(r"(?:N[ºO]?\s*)?(\d{1,5})", number_source)
    street_number = int(number_match.group(1)) if number_match else 0

    block = None
    stair = None
    floor = None

    block_match = re.search(r"\b(?:BLQ|BLOQUE|PORTAL)\s*([A-Z0-9-]+)", upper)
    if block_match:
        block = block_match.group(1)

    stair_match = re.search(r"\b(?:ESC|ESCALERA)\s*([A-Z0-9-]+)", upper)
    if stair_match:
        stair = stair_match.group(1)

    floor_match = re.search(r"\b(?:PISO|BAJO|ENT|ATICO|ÁTICO|\d+º\s*[A-Z]?)\b", upper)
    if floor_match:
        floor = floor_match.group(0)

    return {
        "dirTipo": street_type,
        "dirNombre": street_name[:45],
        "dirNumero": street_number,
        "dirBloque": block,
        "dirEscalera": stair,
        "dirPiso": floor,
    }


def build_aw_cliente_sync_row(
    *,
    id_cliente: Any,
    nombre: Any,
    apellidos: Any,
    dni: Any,
    telefono: Any,
    segundo_telefono: Any,
    movil: Any,
    email: Any,
    dir_codigo_postal: Any,
    dir_localidad: Any,
    dir_numero: Any,
    dir_tipo: Any,
    dir_nombre: Any,
    dir_bloque: Any,
    dir_escalera: Any,
    dir_piso: Any,
    sat: Any,
    id_contable: Any,
    forma_pago: Any,
    cuenta_corriente: Any,
    grupos_gestion: Any,
    comentarios: Any,
    votos: Any,
) -> AwClienteSyncRow | None:
    client_id = normalize_int(id_cliente)
    if client_id is None or client_id <= 0:
        return None

    clean_nombre = clean_client_text(nombre)
    clean_apellidos = clean_client_text(apellidos)

    if clean_nombre is None and clean_apellidos is not None:
        clean_nombre = clean_apellidos
        clean_apellidos = None
    clean_nombre = clean_nombre or "SIN_NOMBRE"

    dni_txt = clean_client_text(dni) or "SIN_DNI"
    localidad = clean_client_text(dir_localidad) or "SIN_LOCALIDAD"
    tipo = clean_client_text(dir_tipo) or "CALLE"
    nombre_calle = (clean_client_text(dir_nombre) or "SIN_DIRECCION")[:45]

    return AwClienteSyncRow(
        id_cliente=client_id,
        nombre=clean_nombre,
        apellidos=clean_apellidos,
        dni=dni_txt,
        telefono=normalize_phone(telefono),
        segundo_telefono=normalize_phone(segundo_telefono),
        movil=normalize_phone(movil),
        email=clean_client_text(email),
        dir_codigo_postal=to_int_with_default(dir_codigo_postal, default=0) or 0,
        dir_localidad=localidad,
        dir_numero=to_int_with_default(dir_numero, default=0) or 0,
        dir_tipo=tipo,
        dir_nombre=nombre_calle,
        dir_bloque=clean_client_text(dir_bloque),
        dir_escalera=clean_client_text(dir_escalera),
        dir_piso=clean_client_text(dir_piso),
        sat=to_int_with_default(sat, default=0) or 0,
        id_contable=to_int_with_default(id_contable, default=None),
        forma_pago=clean_client_text(forma_pago),
        cuenta_corriente=clean_client_text(cuenta_corriente),
        grupos_gestion=clean_client_text(grupos_gestion),
        comentarios=clean_client_text(comentarios),
        votos=to_int_with_default(votos, default=0) or 0,
    )


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def children(element: ET.Element | None, name: str) -> list[ET.Element]:
    if element is None:
        return []
    return [child for child in list(element) if local_name(child.tag) == name]


def first_child(element: ET.Element | None, name: str) -> ET.Element | None:
    found = children(element, name)
    return found[0] if found else None


def find_path(element: ET.Element | None, *path: str) -> ET.Element | None:
    current = element
    for part in path:
        current = first_child(current, part)
        if current is None:
            return None
    return current


def text_path(element: ET.Element | None, *path: str) -> str:
    found = find_path(element, *path)
    return clean_text(found.text if found is not None else "")


def find_first_descendant(element: ET.Element | None, name: str) -> ET.Element | None:
    if element is None:
        return None
    for candidate in element.iter():
        if local_name(candidate.tag) == name:
            return candidate
    return None


def descendant_text(element: ET.Element | None, name: str) -> str:
    found = find_first_descendant(element, name)
    return clean_text(found.text if found is not None else "")


def find_lorus(dt: ET.Element | None) -> ET.Element | None:
    for path in (("locs", "lors", "lorus"), ("locs", "lous", "lorus")):
        lorus = find_path(dt, *path)
        if lorus is not None:
            return lorus
    if dt is None:
        return None
    for element in dt.iter():
        if local_name(element.tag) == "lorus":
            return element
    return None


def build_ssl_context() -> ssl.SSLContext:
    try:
        import certifi
    except ImportError:
        return ssl.create_default_context()
    return ssl.create_default_context(cafile=certifi.where())


def fetch_paraje_from_catastro(refcat: str, timeout: float = 12.0) -> tuple[str | None, str | None]:
    url = f"{CATASTRO_DNPRC_URL}?{urllib.parse.urlencode({'RefCat': normalize_refcat(refcat)})}"
    request = urllib.request.Request(url, headers={"User-Agent": "HidraSmart-Excel2BBDD/1.0"})

    try:
        with urllib.request.urlopen(request, timeout=timeout, context=build_ssl_context()) as response:
            xml_text = response.read().decode("utf-8", errors="replace")
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        return None, f"error HTTP: {exc}"

    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        return None, f"xml invalido: {exc}"

    errors = [
        clean_text(text_path(err, "des"))
        for err in root.iter()
        if local_name(err.tag) == "err"
    ]
    errors = [err for err in errors if err]
    if errors:
        return None, "; ".join(errors)

    for bico in [element for element in root.iter() if local_name(element.tag) == "bico"]:
        bi = first_child(bico, "bi")
        dt = first_child(bi, "dt")
        lorus = find_lorus(dt)
        paraje = clean_text(text_path(lorus, "npa")).upper()
        if paraje:
            return paraje, None

    for candidate in [element for element in root.iter() if local_name(element.tag) == "rcdnp"]:
        dt = first_child(candidate, "dt")
        lorus = find_lorus(dt)
        paraje = clean_text(text_path(lorus, "npa")).upper()
        if paraje:
            return paraje, None

    return None, "catastro no devolvio paraje"


def wfs_parcels_by_zoning_url(cod_zona: str) -> str:
    return f"{CATASTRO_WFS_CP_URL}?{urllib.parse.urlencode({
        'service': 'wfs',
        'version': '2',
        'request': 'getfeature',
        'STOREDQUERIE_ID': 'GetParcelsByZoning',
        'cod_zona': cod_zona,
        'srsname': 'EPSG::4326',
    })}"


def parse_wfs_exception(xml_text: str) -> str:
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError:
        return ""
    errors = [
        clean_text(element.text)
        for element in root.iter()
        if local_name(element.tag) in {"ExceptionText", "ServiceException"}
    ]
    return "; ".join(error for error in errors if error)


def parse_float_list(value: str) -> list[float]:
    numbers: list[float] = []
    for part in clean_text(value).split():
        try:
            numbers.append(float(part))
        except ValueError:
            continue
    return numbers


def format_wkt_number(value: float) -> str:
    return f"{value:.8f}".rstrip("0").rstrip(".")


def read_wfs_ring_wkt_points(ring_element: ET.Element | None) -> list[str]:
    pos_list = find_first_descendant(ring_element, "posList")
    if pos_list is None or not pos_list.text:
        return []
    numbers = parse_float_list(pos_list.text)
    if len(numbers) < 4:
        return []

    points: list[str] = []
    # Catastro devuelve EPSG::4326 como lat lon; WKT usa x y, es decir lon lat.
    for lat, lon in zip(numbers[0::2], numbers[1::2], strict=False):
        points.append(f"{format_wkt_number(lon)} {format_wkt_number(lat)}")
    return points


def wfs_feature_to_multipolygon_wkt(feature: ET.Element) -> str | None:
    polygons: list[str] = []
    for patch in [element for element in feature.iter() if local_name(element.tag) == "PolygonPatch"]:
        exterior = find_path(patch, "exterior", "LinearRing")
        exterior_points = read_wfs_ring_wkt_points(exterior)
        if len(exterior_points) < 4:
            continue
        rings = ["(" + ", ".join(exterior_points) + ")"]
        for interior in children(patch, "interior"):
            interior_points = read_wfs_ring_wkt_points(first_child(interior, "LinearRing"))
            if len(interior_points) >= 4:
                rings.append("(" + ", ".join(interior_points) + ")")
        polygons.append("(" + ", ".join(rings) + ")")

    if not polygons:
        return None
    return "MULTIPOLYGON (" + ", ".join(polygons) + ")"


def normalize_wfs_date(value: str) -> str | None:
    txt = clean_text(value)
    if not txt:
        return None
    return txt.split("T", 1)[0][:10] or None


def parse_wfs_parcel_geometries(xml_text: str) -> tuple[dict[str, CatastroParcelGeometry], str | None]:
    if not xml_text.strip():
        return {}, "respuesta vacia"
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        return {}, f"xml WFS invalido: {exc}"

    exception = parse_wfs_exception(xml_text)
    if exception:
        return {}, exception

    geometries: dict[str, CatastroParcelGeometry] = {}
    for element in root.iter():
        if local_name(element.tag) != "CadastralParcel":
            continue
        refcat = normalize_refcat(descendant_text(element, "nationalCadastralReference"))
        if not refcat:
            local_id = descendant_text(element, "localId")
            refcat = normalize_refcat(local_id)
        geometry_wkt = wfs_feature_to_multipolygon_wkt(element)
        fecha_alta = normalize_wfs_date(descendant_text(element, "beginLifespanVersion"))
        if refcat and geometry_wkt:
            geometries[refcat] = CatastroParcelGeometry(
                geometry_wkt=geometry_wkt,
                fecha_alta=fecha_alta,
            )

    return geometries, None if geometries else "catastro no devolvio geometrias de parcelas"


def fetch_parcel_geometries_from_catastro_zoning(
    cod_zona: str, timeout: float = 25.0
) -> tuple[dict[str, CatastroParcelGeometry], str | None]:
    url = wfs_parcels_by_zoning_url(cod_zona)
    request = urllib.request.Request(url, headers={"User-Agent": "HidraSmart-Excel2BBDD/1.0"})
    try:
        with urllib.request.urlopen(request, timeout=timeout, context=build_ssl_context()) as response:
            body = response.read()
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        return {}, f"error HTTP: {exc}"

    xml_text = body.decode("utf-8", errors="replace")
    if "�" in xml_text[:500]:
        xml_text = body.decode("ISO-8859-1", errors="replace")
    return parse_wfs_parcel_geometries(xml_text)


def resolve_parcelas_shp_file(base_dir: Path) -> Path | None:
    candidates = [
        base_dir / "SHP" / "parcelas" / "parcelas_actualizadas.SHP",
        base_dir / "SHP" / "parcelas" / "parcelas_actualizadas.shp",
        base_dir / "parcelas" / "parcelas_actualizadas.SHP",
        base_dir / "parcelas" / "parcelas_actualizadas.shp",
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    return None


def resolve_subparcelas_shp_file(base_dir: Path) -> Path | None:
    candidates = [
        base_dir / "SHP" / "subparcelas" / "subparcelas_actualizadas.SHP",
        base_dir / "SHP" / "subparcelas" / "subparcelas_actualizadas.shp",
        base_dir / "subparcelas" / "subparcelas_actualizadas.SHP",
        base_dir / "subparcelas" / "subparcelas_actualizadas.shp",
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    return None


def load_shp_reader_dependencies() -> tuple[Any, Any, Any, Any, Any, Any]:
    import shapefile
    from pyproj import CRS, Transformer
    from shapely.geometry import MultiPolygon, shape as shapely_shape
    from shapely.ops import transform as shapely_transform

    return shapefile, CRS, Transformer, MultiPolygon, shapely_shape, shapely_transform


def shp_geometry_wkt(shape_record: Any, transformer: Any, MultiPolygon: Any, shapely_shape: Any, shapely_transform: Any) -> str | None:
    geom = shapely_shape(shape_record.shape.__geo_interface__)
    geom = shapely_transform(transformer.transform, geom)
    if geom.geom_type == "Polygon":
        geom = MultiPolygon([geom])
    if geom.is_empty:
        return None
    return geom.wkt


def load_parcel_geometries_from_shp(base_dir: Path) -> tuple[dict[str, CatastroParcelGeometry], str | None]:
    shp_path = resolve_parcelas_shp_file(base_dir)
    if shp_path is None:
        return {}, "no existe SHP a BBDD/SHP/parcelas/parcelas_actualizadas.SHP"

    try:
        shapefile, CRS, Transformer, MultiPolygon, shapely_shape, shapely_transform = load_shp_reader_dependencies()
    except ImportError as exc:
        return {}, f"dependencia SHP no disponible: {exc}"

    try:
        prj_path = shp_path.with_suffix(".prj")
        source_crs = CRS.from_wkt(prj_path.read_text(encoding="utf-8")) if prj_path.is_file() else CRS.from_epsg(25830)
        transformer = Transformer.from_crs(source_crs, CRS.from_epsg(4326), always_xy=True)
        reader = shapefile.Reader(str(shp_path))
        field_names = [field[0] for field in reader.fields[1:]]
        refcat_field = next((name for name in field_names if normalize_excel_header(name) == "refcat"), None)
        fecha_alta_field = next((name for name in field_names if normalize_excel_header(name) == "fechaalta"), None)
        if refcat_field is None:
            return {}, f"{shp_path.name} no contiene campo REFCAT"

        geometries: dict[str, CatastroParcelGeometry] = {}
        for shape_record in reader.iterShapeRecords():
            record = dict(zip(field_names, shape_record.record, strict=False))
            refcat = normalize_refcat(record.get(refcat_field))
            if not refcat:
                continue
            geometry_wkt = shp_geometry_wkt(shape_record, transformer, MultiPolygon, shapely_shape, shapely_transform)
            if not geometry_wkt:
                continue
            fecha_alta = normalize_date(record.get(fecha_alta_field)) if fecha_alta_field else None
            geometries[refcat] = CatastroParcelGeometry(
                geometry_wkt=geometry_wkt,
                fecha_alta=fecha_alta,
            )
    except Exception as exc:
        return {}, f"error leyendo {shp_path.name}: {exc}"

    return geometries, None if geometries else f"{shp_path.name} no contiene geometrias utilizables"


def format_subparcela_catastro(value: str) -> str:
    text = clean_text(value).upper()
    if not text or text == "0":
        return "000A"
    if len(text) == 1 and text.isalpha():
        return f"000{text}"
    if text.isdigit():
        return text.zfill(4)
    if len(text) < 4:
        return text.rjust(4, "0")
    return text


def parse_cultivo_map_from_dnprc(xml_text: str, parent_refcat: str) -> tuple[dict[str, str], str | None]:
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        return {}, f"xml invalido: {exc}"

    errors = [
        clean_text(text_path(err, "des"))
        for err in root.iter()
        if local_name(err.tag) == "err"
    ]
    errors = [err for err in errors if err]
    if errors:
        return {}, "; ".join(errors)

    parent_refcat = normalize_refcat(parent_refcat)
    cultivo_map: dict[str, str] = {}
    bicos = [element for element in root.iter() if local_name(element.tag) == "bico"]
    total_spr = 0
    spr_without_dspr = 0
    dcc_empty = 0
    dcc_values: list[str] = []

    for bico in bicos:
        sprs = [element for element in bico.iter() if local_name(element.tag) == "spr"]
        if not sprs:
            continue
        total_spr += len(sprs)
        for spr in sprs:
            dspr = first_child(spr, "dspr")
            if dspr is None:
                spr_without_dspr += 1
                continue
            sub = format_subparcela_catastro(text_path(spr, "cspr"))
            cultivo = clean_text(text_path(dspr, "dcc")).upper()
            if not cultivo:
                dcc_empty += 1
                continue
            if len(dcc_values) < 5:
                dcc_values.append(cultivo)
            # clave larga (000A)
            k_long = normalize_refcat(f"{parent_refcat}{sub}")
            cultivo_map[k_long] = cultivo
            # clave corta (A) si aplica
            sub_short = sub.lstrip("0")
            if sub_short:
                k_short = normalize_refcat(f"{parent_refcat}{sub_short}")
                cultivo_map[k_short] = cultivo
            # algunos registros guardan la subparcela base sin sufijo
            if sub == "000A":
                cultivo_map[parent_refcat] = cultivo
    if not cultivo_map:
        sample = ", ".join(dcc_values) if dcc_values else "<sin dcc>"
        return (
            {},
            (
                "catastro no devolvio cultivo/aprovechamiento util "
                f"(bico={len(bicos)}, spr={total_spr}, spr_sin_dspr={spr_without_dspr}, "
                f"dcc_vacio={dcc_empty}, dcc_muestra={sample})"
            ),
        )
    return cultivo_map, None


def fetch_dnprc_xml(refcat: str, timeout: float = 12.0) -> tuple[str | None, str | None]:
    url = f"{CATASTRO_DNPRC_URL}?{urllib.parse.urlencode({'RefCat': normalize_refcat(refcat)})}"
    request = urllib.request.Request(url, headers={"User-Agent": "HidraSmart-Excel2BBDD/1.0"})
    try:
        with urllib.request.urlopen(request, timeout=timeout, context=build_ssl_context()) as response:
            return response.read().decode("utf-8", errors="replace"), None
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        return None, f"error HTTP: {exc}"


def parent_refcat_to_dnppp_codes(parent_refcat: str) -> tuple[str, str, str, str] | None:
    ref = normalize_refcat(parent_refcat)
    if len(ref) < 14:
        return None
    cod_provincia = ref[0:2]
    cod_municipio = ref[2:5]
    poligono = ref[6:9]
    parcela = ref[9:14]
    if not (cod_provincia + cod_municipio + poligono + parcela).isdigit():
        return None
    return cod_provincia, cod_municipio, poligono, parcela


def fetch_dnppp_candidate_refcats(parent_refcat: str, timeout: float = 12.0) -> tuple[list[str], str | None]:
    codes = parent_refcat_to_dnppp_codes(parent_refcat)
    if codes is None:
        return [], "no se pudieron derivar codigos provincia/municipio/poligono/parcela desde refcat"

    cod_provincia, cod_municipio, poligono, parcela = codes
    params = {
        "CodigoProvincia": cod_provincia,
        "CodigoMunicipio": cod_municipio,
        "CodigoMunicipioINE": "",
        "Poligono": poligono,
        "Parcela": parcela,
    }
    url = f"{CATASTRO_DNPPP_CODIGOS_URL}?{urllib.parse.urlencode(params)}"
    request = urllib.request.Request(url, headers={"User-Agent": "HidraSmart-Excel2BBDD/1.0"})
    try:
        with urllib.request.urlopen(request, timeout=timeout, context=build_ssl_context()) as response:
            xml_text = response.read().decode("utf-8", errors="replace")
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        return [], f"error HTTP en DNPPP_Codigos: {exc}"

    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        return [], f"xml invalido DNPPP_Codigos: {exc}"

    errors = [
        clean_text(text_path(err, "des"))
        for err in root.iter()
        if local_name(err.tag) == "err"
    ]
    errors = [err for err in errors if err]
    if errors:
        return [], "; ".join(errors)

    refs: list[str] = []
    for rcdnp in [element for element in root.iter() if local_name(element.tag) == "rcdnp"]:
        rc = first_child(rcdnp, "rc")
        pc1 = clean_text(text_path(rc, "pc1"))
        pc2 = clean_text(text_path(rc, "pc2"))
        car = clean_text(text_path(rc, "car"))
        cc1 = clean_text(text_path(rc, "cc1"))
        cc2 = clean_text(text_path(rc, "cc2"))

        ref14 = normalize_refcat(f"{pc1}{pc2}")
        if ref14:
            refs.append(ref14)
        ref20 = normalize_refcat(f"{pc1}{pc2}{car}{cc1}{cc2}")
        if ref20:
            refs.append(ref20)

    refs = list(dict.fromkeys(refs))
    if not refs:
        return [], "DNPPP_Codigos sin referencias candidatas"
    return refs, None


def fetch_cultivo_map_from_catastro(parent_refcat: str, timeout: float = 12.0) -> tuple[dict[str, str], str | None]:
    parent_refcat = normalize_refcat(parent_refcat)[:14]

    xml_text, primary_http_error = fetch_dnprc_xml(parent_refcat, timeout=timeout)
    if xml_text is not None:
        cultivo_map, parse_error = parse_cultivo_map_from_dnprc(xml_text, parent_refcat)
        if cultivo_map:
            return cultivo_map, None
        primary_error = parse_error or "DNPRC sin datos de cultivo"
    else:
        cultivo_map = {}
        primary_error = primary_http_error or "DNPRC sin respuesta"

    candidate_refs, dnppp_error = fetch_dnppp_candidate_refcats(parent_refcat, timeout=timeout)
    if not candidate_refs:
        return {}, f"{primary_error} | fallback DNPPP_Codigos: {dnppp_error or 'sin candidatos'}"

    merged_map: dict[str, str] = {}
    fallback_errors: list[str] = []

    for candidate_ref in candidate_refs:
        xml_candidate, http_error = fetch_dnprc_xml(candidate_ref, timeout=timeout)
        if xml_candidate is None:
            fallback_errors.append(f"{candidate_ref}: {http_error}")
            continue
        candidate_map, parse_error = parse_cultivo_map_from_dnprc(xml_candidate, parent_refcat)
        if candidate_map:
            merged_map.update(candidate_map)
        elif parse_error:
            fallback_errors.append(f"{candidate_ref}: {parse_error}")

    if merged_map:
        return merged_map, None

    details = " | ".join(fallback_errors[:4]) if fallback_errors else "sin detalle adicional"
    return (
        {},
        f"{primary_error} | fallback DNPPP_Codigos sin cultivo ({len(candidate_refs)} candidatos): {details}",
    )


def enrich_poligonos_cultivo_from_catastro(
    source_rows: dict[str, PoligonoCultivoSourceRow],
    target_refcats: list[str],
    log_callback: Any | None = None,
) -> tuple[int, int]:
    parent_cache: dict[str, dict[str, str]] = {}
    ok = 0
    errors = 0

    for index, refcat_poligono in enumerate(target_refcats, start=1):
        row = source_rows.get(refcat_poligono)
        if row is None:
            continue
        parent_refcat = normalize_refcat(row.parent_refcat or refcat_poligono)[:14]
        cultivo_map = parent_cache.get(parent_refcat)
        if cultivo_map is None:
            cultivo_map, error = fetch_cultivo_map_from_catastro(parent_refcat)
            parent_cache[parent_refcat] = cultivo_map
            if error and not cultivo_map:
                if log_callback is not None:
                    log_callback(
                        f"[Catastro cultivo INSERT {index}/{len(target_refcats)}] ERROR parent={parent_refcat}: {error}"
                    )
                errors += 1
                continue

        cultivo = cultivo_map.get(normalize_refcat(refcat_poligono))
        if not cultivo:
            sample_keys = ", ".join(list(cultivo_map.keys())[:5]) if cultivo_map else "<sin claves>"
            if log_callback is not None:
                log_callback(
                    f"[Catastro cultivo INSERT {index}/{len(target_refcats)}] SIN MATCH ref={refcat_poligono}. "
                    f"Claves disponibles muestra: {sample_keys}"
                )
            errors += 1
            continue

        row.cultivo_aprovechamiento = cultivo
        ok += 1
        if log_callback is not None:
            log_callback(
                f"[Catastro cultivo INSERT {index}/{len(target_refcats)}] {refcat_poligono} -> {cultivo}"
            )

    return ok, errors


def is_cultivo_improductivo(value: Any) -> bool:
    return "IMPRODUCTIV" in normalize_refcat(value)


def parse_poligono_parcela(refcat: str) -> tuple[int | None, int | None]:
    if len(refcat) >= 14 and refcat[5:6].isalpha():
        try:
            return int(refcat[6:9]), int(refcat[9:14])
        except ValueError:
            return None, None
    return None, None


def build_refcat_poligono(parent_refcat: str, subparcela: str) -> str:
    if not subparcela:
        return parent_refcat
    return f"{parent_refcat}{subparcela}"


def parent_refcat_from_poligono(refcat_poligono: str) -> str:
    cleaned = normalize_refcat(refcat_poligono)
    return cleaned[:14] if len(cleaned) >= 14 else cleaned


def allowed_sectors_for_schema(schema: str) -> set[int]:
    schema_l = schema.strip().lower()
    mapping = {
        "hidrasmart_is_b1": {1},
        "hidrasmart_is_b2": {2, 6},
        "hidrasmart_is_b3": {3},
        "hidrasmart_is_b4": {4},
        "hidrasmart_is_b5": {5},
    }
    if schema_l not in mapping:
        raise ValueError(
            f"No hay reglas de sector para {schema}. Soportadas: hidrasmart_is_b1..hidrasmart_is_b5."
        )
    return mapping[schema_l]


def sql_string(value: Any) -> str:
    txt = str(value or "").strip()
    if not txt:
        return "NULL"
    return "'" + txt.replace("'", "''") + "'"


def sql_number(value: Any) -> str:
    if value is None:
        return "NULL"
    try:
        num = float(value)
    except (TypeError, ValueError):
        return "NULL"
    if num.is_integer():
        return str(int(num))
    return str(num)


def sql_date(value: str | None) -> str:
    return "NULL" if not value else sql_string(value)


def sql_required_date(value: str | None) -> str:
    return "CURDATE()" if not value else sql_string(value)


def sql_geometry(value: str | None) -> str:
    if not value:
        return "NULL"
    return f"ST_GeomFromText({sql_string(value)}, 4326)"


def sql_parent_fecha_alta(schema: str, row: PoligonoCultivoSourceRow) -> str:
    if row.fecha_alta:
        return sql_string(row.fecha_alta)
    return (
        f"(SELECT p.fechaAlta FROM {schema}.ge_parcelas p "
        f"WHERE p.refCat = {sql_string(row.parent_refcat)} LIMIT 1)"
    )


def sql_parent_geometry(schema: str, row: PoligonoCultivoSourceRow) -> str:
    if row.geometry_wkt:
        return sql_geometry(row.geometry_wkt)
    return (
        f"(SELECT p.geometrygood FROM {schema}.ge_parcelas p "
        f"WHERE p.refCat = {sql_string(row.parent_refcat)} LIMIT 1)"
    )


def resolve_optional_excel_file(base_dir: Path) -> Path | None:
    candidates = [
        base_dir.parent / "ficheros" / "usuariosParcelasUsos.xlsx",
        base_dir / "ficheros" / "usuariosParcelasUsos.xlsx",
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    return None


def resolve_optional_excel_clientes_file(base_dir: Path) -> Path | None:
    candidates = [
        base_dir.parent / "ficheros" / "Copia de usuarios (4).xlsx",
        base_dir / "ficheros" / "Copia de usuarios (4).xlsx",
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    return None


def load_excel_clientes_rows(excel_path: Path | None) -> tuple[dict[int, AwClienteSyncRow], str]:
    if excel_path is None:
        return {}, "Aviso: no existe ficheros/Copia de usuarios (4).xlsx. No se puede generar SQL de aw_clientes."

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return {}, f"Aviso: {excel_path.name} no tiene cabecera. No se puede generar SQL de aw_clientes."

    header_index: dict[str, int] = {}
    for i, cell in enumerate(header_row):
        normalized = normalize_excel_header(cell)
        if normalized and normalized not in header_index:
            header_index[normalized] = i

    def idx_for(field_name: str) -> int | None:
        aliases = AW_CLIENTES_EXCEL_HEADER_ALIASES[field_name]
        for alias in aliases:
            pos = header_index.get(alias)
            if pos is not None:
                return pos
        return None

    id_idx = idx_for("id_cliente")
    if id_idx is None:
        return {}, (
            f"Aviso: {excel_path.name} no contiene columna de id cliente (ej: 'Número de usuario'). "
            "No se puede generar SQL de aw_clientes."
        )

    indexed_fields = {
        "nombre": idx_for("nombre"),
        "apellidos": idx_for("apellidos"),
        "direccion": idx_for("direccion"),
        "poblacion": idx_for("poblacion"),
        "cp": idx_for("cp"),
        "telefono": idx_for("telefono"),
        "segundo_telefono": idx_for("segundo_telefono"),
        "movil": idx_for("movil"),
        "email": idx_for("email"),
        "nif": idx_for("nif"),
        "votos": idx_for("votos"),
        "comentarios": idx_for("comentarios"),
        "sat": idx_for("sat"),
        "id_contable": idx_for("id_contable"),
        "forma_pago": idx_for("forma_pago"),
        "cuenta_corriente": idx_for("cuenta_corriente"),
        "grupos_gestion": idx_for("grupos_gestion"),
    }

    rows_map: dict[int, AwClienteSyncRow] = {}
    skipped_rows = 0
    duplicated_ids = 0

    for row in sheet.iter_rows(min_row=2, values_only=True):
        raw_client_id = row[id_idx] if id_idx is not None and id_idx < len(row) else None
        if normalize_int(raw_client_id) is None:
            skipped_rows += 1
            continue

        def val(field: str) -> Any:
            index = indexed_fields[field]
            if index is None or index >= len(row):
                return None
            return row[index]

        address_data = split_aw_client_address(val("direccion"))
        normalized = build_aw_cliente_sync_row(
            id_cliente=raw_client_id,
            nombre=val("nombre"),
            apellidos=val("apellidos"),
            dni=val("nif"),
            telefono=val("telefono"),
            segundo_telefono=val("segundo_telefono"),
            movil=val("movil"),
            email=val("email"),
            dir_codigo_postal=val("cp"),
            dir_localidad=val("poblacion"),
            dir_numero=address_data.get("dirNumero"),
            dir_tipo=address_data.get("dirTipo"),
            dir_nombre=address_data.get("dirNombre"),
            dir_bloque=address_data.get("dirBloque"),
            dir_escalera=address_data.get("dirEscalera"),
            dir_piso=address_data.get("dirPiso"),
            sat=val("sat"),
            id_contable=val("id_contable"),
            forma_pago=val("forma_pago"),
            cuenta_corriente=val("cuenta_corriente"),
            grupos_gestion=val("grupos_gestion"),
            comentarios=val("comentarios"),
            votos=val("votos"),
        )
        if normalized is None:
            skipped_rows += 1
            continue

        if normalized.id_cliente in rows_map and rows_map[normalized.id_cliente] != normalized:
            duplicated_ids += 1
        rows_map[normalized.id_cliente] = normalized

    return (
        rows_map,
        (
            f"Excel clientes aw_clientes: {excel_path.name}. Clientes utilizables: {len(rows_map)} "
            f"(filas ignoradas: {skipped_rows}, ids repetidos sobrescritos: {duplicated_ids})."
        ),
    )


def parse_excel_sector(value: Any) -> tuple[int | None, str | None]:
    txt = str(value or "").strip().upper()
    if not txt:
        return None, None
    digits = "".join(ch for ch in txt if ch.isdigit())
    if not digits:
        return None, None
    sector_num = int(digits)
    return sector_num, f"SECTOR {sector_num}"


def load_excel_cliente_parcela_relations(
    excel_path: Path | None,
) -> tuple[dict[tuple[int, int], set[int]], str]:
    if excel_path is None:
        return {}, "Aviso: no existe ficheros/usuariosParcelasUsos.xlsx. No se puede generar parcela_cliente."

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return {}, f"Aviso: {excel_path.name} no tiene cabecera. No se puede generar parcela_cliente."

    headers = [str(cell).strip().lower() if cell is not None else "" for cell in header_row]
    idx = {h: i for i, h in enumerate(headers)}

    user_header = None
    for candidate in ("nº usuario", "n° usuario", "numero de usuario", "número de usuario", "idcliente"):
        if candidate in idx:
            user_header = candidate
            break

    if user_header is None or "poligono" not in idx or "parcela" not in idx:
        return {}, (
            f"Aviso: {excel_path.name} no contiene columnas minimas (nº usuario, poligono, parcela). "
            "No se puede generar parcela_cliente."
        )

    relations: dict[tuple[int, int], set[int]] = defaultdict(set)
    skipped_rows = 0
    for row in sheet.iter_rows(min_row=2, values_only=True):
        poligono = normalize_int(row[idx["poligono"]])
        parcela = normalize_int(row[idx["parcela"]])
        id_cliente = normalize_int(row[idx[user_header]])
        if poligono is None or parcela is None or id_cliente is None:
            skipped_rows += 1
            continue
        relations[(poligono, parcela)].add(id_cliente)

    total_pairs = sum(len(clientes) for clientes in relations.values())
    return (
        dict(relations),
        (
            f"Excel clientes: {excel_path.name}. Relaciones parcela-cliente: {total_pairs} "
            f"(parcelas: {len(relations)}, filas ignoradas: {skipped_rows})."
        ),
    )


def load_excel_poligono_cliente_relations(
    excel_path: Path | None,
) -> tuple[dict[tuple[int, int, str], set[int]], str]:
    if excel_path is None:
        return {}, "Aviso: no existe ficheros/usuariosParcelasUsos.xlsx. No se puede generar poligono_cliente."

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return {}, f"Aviso: {excel_path.name} no tiene cabecera. No se puede generar poligono_cliente."

    headers = [str(cell).strip().lower() if cell is not None else "" for cell in header_row]
    idx = {h: i for i, h in enumerate(headers)}

    user_header = None
    for candidate in ("nº usuario", "n° usuario", "numero de usuario", "número de usuario", "idcliente"):
        if candidate in idx:
            user_header = candidate
            break

    subparcela_header = None
    for candidate in ("subparcela", "sub parcela", "letra", "subparce"):
        if candidate in idx:
            subparcela_header = candidate
            break

    refcat_header = None
    for candidate in ("refcatpoligono", "refcat poligono", "refcat"):
        if candidate in idx:
            refcat_header = candidate
            break

    if user_header is None or "poligono" not in idx or "parcela" not in idx or (
        subparcela_header is None and refcat_header is None
    ):
        return {}, (
            f"Aviso: {excel_path.name} no contiene columnas minimas "
            "(nº usuario, poligono, parcela, subparcela). No se puede generar poligono_cliente."
        )

    relations: dict[tuple[int, int, str], set[int]] = defaultdict(set)
    skipped_rows = 0
    last_subparcela_by_parcela: dict[tuple[int, int], str] = {}
    for row in sheet.iter_rows(min_row=2, values_only=True):
        poligono = None
        parcela = None
        subparcela = ""

        if refcat_header is not None:
            key = build_poligono_key(row[idx[refcat_header]])
            if key is not None:
                poligono, parcela, subparcela = key

        if poligono is None:
            poligono = normalize_int(row[idx["poligono"]])
        if parcela is None:
            parcela = normalize_int(row[idx["parcela"]])
        if not subparcela and subparcela_header is not None:
            subparcela = normalize_subparcela(row[idx[subparcela_header]])
        if not subparcela and poligono is not None and parcela is not None:
            subparcela = last_subparcela_by_parcela.get((poligono, parcela), "")

        id_cliente = normalize_int(row[idx[user_header]])
        if poligono is None or parcela is None or not subparcela or id_cliente is None:
            skipped_rows += 1
            continue
        last_subparcela_by_parcela[(poligono, parcela)] = subparcela
        relations[(poligono, parcela, subparcela)].add(id_cliente)

    total_pairs = sum(len(clientes) for clientes in relations.values())
    return (
        dict(relations),
        (
            f"Excel clientes: {excel_path.name}. Relaciones subparcela-cliente: {total_pairs} "
            f"(subparcelas: {len(relations)}, filas ignoradas: {skipped_rows})."
        ),
    )


def first_header_index(headers: dict[str, int], candidates: tuple[str, ...]) -> int | None:
    for candidate in candidates:
        normalized = normalize_excel_header(candidate)
        pos = headers.get(normalized)
        if pos is not None:
            return pos
    return None


def shp_field_lookup(field_names: list[str], *candidates: str) -> str | None:
    normalized = {normalize_excel_header(candidate) for candidate in candidates}
    for field_name in field_names:
        if normalize_excel_header(field_name) in normalized:
            return field_name
    return None


def load_shp_parcelas_rows(base_dir: Path) -> tuple[dict[str, ParcelaRow], str]:
    shp_path = resolve_parcelas_shp_file(base_dir)
    if shp_path is None:
        return {}, "Aviso: no existe SHP/parcelas/parcelas_actualizadas.SHP. No se puede generar ge_parcelas desde SHP."

    try:
        shapefile, CRS, Transformer, MultiPolygon, shapely_shape, shapely_transform = load_shp_reader_dependencies()
    except ImportError as exc:
        return {}, f"Aviso: dependencia SHP no disponible: {exc}. No se puede generar ge_parcelas desde SHP."

    try:
        prj_path = shp_path.with_suffix(".prj")
        source_crs = CRS.from_wkt(prj_path.read_text(encoding="utf-8")) if prj_path.is_file() else CRS.from_epsg(25830)
        transformer = Transformer.from_crs(source_crs, CRS.from_epsg(4326), always_xy=True)
        reader = shapefile.Reader(str(shp_path))
        field_names = [field[0] for field in reader.fields[1:]]

        refcat_field = shp_field_lookup(field_names, "refcat")
        if refcat_field is None:
            return {}, f"Aviso: {shp_path.name} no contiene campo REFCAT. No se puede generar ge_parcelas desde SHP."

        sector_field = shp_field_lookup(field_names, "sector")
        area_field = shp_field_lookup(field_names, "area")
        fecha_alta_field = shp_field_lookup(field_names, "fechaalta", "fecha alta")
        fecha_baja_field = shp_field_lookup(field_names, "fechabaja", "fecha baja")
        poligono_field = shp_field_lookup(field_names, "masa", "poligono")
        parcela_field = shp_field_lookup(field_names, "parcela")

        rows: dict[str, ParcelaRow] = {}
        skipped_rows = 0
        duplicate_rows = 0
        conflicting_duplicates = 0
        for shape_record in reader.iterShapeRecords():
            record = dict(zip(field_names, shape_record.record, strict=False))
            refcat = parent_refcat_from_poligono(normalize_refcat(record.get(refcat_field)))
            if not refcat:
                skipped_rows += 1
                continue

            poligono, parcela = parse_poligono_parcela(refcat)
            if poligono is None and poligono_field is not None:
                poligono = normalize_int(record.get(poligono_field))
            if parcela is None and parcela_field is not None:
                parcela = normalize_int(record.get(parcela_field))

            sector_num = None
            sector_txt = None
            if sector_field is not None:
                sector_num, sector_txt = parse_excel_sector(record.get(sector_field))

            incoming = ParcelaRow(
                refcat=refcat,
                area=normalize_float(record.get(area_field)) if area_field is not None else None,
                fecha_alta=normalize_date(record.get(fecha_alta_field)) if fecha_alta_field is not None else None,
                fecha_baja=normalize_date(record.get(fecha_baja_field)) if fecha_baja_field is not None else None,
                sector_num=sector_num,
                sector=sector_txt,
                paraje=None,
                termino_municipal=None,
                poligono=poligono,
                parcela=parcela,
                geometry_wkt=shp_geometry_wkt(shape_record, transformer, MultiPolygon, shapely_shape, shapely_transform),
            )

            existing = rows.get(refcat)
            if existing is not None:
                duplicate_rows += 1
                if existing.area != incoming.area or existing.sector_num != incoming.sector_num:
                    conflicting_duplicates += 1
                continue
            rows[refcat] = incoming
    except Exception as exc:
        return {}, f"Aviso: error leyendo {shp_path.name}: {exc}. No se puede generar ge_parcelas desde SHP."

    return (
        rows,
        (
            f"SHP parcelas ge_parcelas: {shp_path.name}. refcat padre utilizables: {len(rows)} "
            f"(filas ignoradas: {skipped_rows}, duplicadas: {duplicate_rows}, "
            f"duplicadas conflictivas: {conflicting_duplicates})."
        ),
    )


def load_shp_poligonos_cultivo_rows(base_dir: Path) -> tuple[dict[str, PoligonoCultivoSourceRow], str]:
    shp_path = resolve_subparcelas_shp_file(base_dir)
    if shp_path is None:
        return {}, "Aviso: no existe SHP/subparcelas/subparcelas_actualizadas.SHP. No se puede generar ge_poligonoscultivo desde SHP."

    parent_rows, parent_status = load_shp_parcelas_rows(base_dir)
    parent_sectors = {refcat: row.sector_num for refcat, row in parent_rows.items()}

    try:
        shapefile, CRS, Transformer, MultiPolygon, shapely_shape, shapely_transform = load_shp_reader_dependencies()
    except ImportError as exc:
        return {}, f"Aviso: dependencia SHP no disponible: {exc}. No se puede generar ge_poligonoscultivo desde SHP."

    try:
        prj_path = shp_path.with_suffix(".prj")
        source_crs = CRS.from_wkt(prj_path.read_text(encoding="utf-8")) if prj_path.is_file() else CRS.from_epsg(25830)
        transformer = Transformer.from_crs(source_crs, CRS.from_epsg(4326), always_xy=True)
        reader = shapefile.Reader(str(shp_path))
        field_names = [field[0] for field in reader.fields[1:]]

        refcat_field = shp_field_lookup(field_names, "refcat")
        subparcela_field = shp_field_lookup(field_names, "subparce", "subparcela", "letra")
        if refcat_field is None or subparcela_field is None:
            return {}, (
                f"Aviso: {shp_path.name} no contiene campos REFCAT/SUBPARCE. "
                "No se puede generar ge_poligonoscultivo desde SHP."
            )

        area_field = shp_field_lookup(field_names, "area")
        fecha_alta_field = shp_field_lookup(field_names, "fechaalta", "fecha alta")
        fecha_baja_field = shp_field_lookup(field_names, "fechabaja", "fecha baja")

        rows: dict[str, PoligonoCultivoSourceRow] = {}
        skipped_rows = 0
        duplicate_rows = 0
        conflicting_duplicates = 0
        for shape_record in reader.iterShapeRecords():
            record = dict(zip(field_names, shape_record.record, strict=False))
            parent_refcat = parent_refcat_from_poligono(normalize_refcat(record.get(refcat_field)))
            raw_subparcela = normalize_refcat(record.get(subparcela_field))
            subparcela = normalize_subparcela(raw_subparcela)
            if not parent_refcat or not raw_subparcela:
                skipped_rows += 1
                continue

            refcat_poligono = build_refcat_poligono(parent_refcat, subparcela)
            incoming = PoligonoCultivoSourceRow(
                refcat_poligono=refcat_poligono,
                parent_refcat=parent_refcat,
                sector_num=parent_sectors.get(parent_refcat),
                fecha_alta=normalize_date(record.get(fecha_alta_field)) if fecha_alta_field is not None else None,
                fecha_baja=normalize_date(record.get(fecha_baja_field)) if fecha_baja_field is not None else None,
                dimension_ha=to_hectares(normalize_float(record.get(area_field))) if area_field is not None else None,
                poligono_cat=subparcela or None,
                cultivo_aprovechamiento=None,
                geometry_wkt=shp_geometry_wkt(shape_record, transformer, MultiPolygon, shapely_shape, shapely_transform),
            )

            existing = rows.get(refcat_poligono)
            if existing is not None:
                duplicate_rows += 1
                if existing.dimension_ha != incoming.dimension_ha or existing.poligono_cat != incoming.poligono_cat:
                    conflicting_duplicates += 1
                continue
            rows[refcat_poligono] = incoming
    except Exception as exc:
        return {}, f"Aviso: error leyendo {shp_path.name}: {exc}. No se puede generar ge_poligonoscultivo desde SHP."

    return (
        rows,
        (
            f"SHP subparcelas ge_poligonoscultivo: {shp_path.name}. refcat utilizables: {len(rows)} "
            f"(filas ignoradas: {skipped_rows}, duplicadas: {duplicate_rows}, "
            f"duplicadas conflictivas: {conflicting_duplicates}; sectores desde parcelas: {parent_status})."
        ),
    )


def load_excel_parcelas_rows(
    excel_path: Path | None,
) -> tuple[dict[str, ParcelaRow], str]:
    if excel_path is None:
        return {}, "Aviso: no existe ficheros/usuariosParcelasUsos.xlsx. No se puede generar ge_parcelas desde Excel."

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return {}, f"Aviso: {excel_path.name} no tiene cabecera. No se puede generar ge_parcelas."

    headers: dict[str, int] = {}
    for i, cell in enumerate(header_row):
        normalized = normalize_excel_header(cell)
        if normalized and normalized not in headers:
            headers[normalized] = i

    refcat_idx = first_header_index(headers, ("refcat", "refcat parcela", "refcatparcela"))
    if refcat_idx is None:
        return {}, (
            f"Aviso: {excel_path.name} no contiene columna refcat. "
            "No se puede generar ge_parcelas desde Excel."
        )

    sector_idx = first_header_index(headers, ("sector",))
    paraje_idx = first_header_index(headers, ("paraje",))
    termino_idx = first_header_index(headers, ("termino municipal", "terminomunicipal", "municipio"))
    poligono_idx = first_header_index(headers, ("poligono",))
    parcela_idx = first_header_index(headers, ("parcela",))
    dimension_idx = first_header_index(
        headers,
        (
            "superficie(ha)",
            "superficie ha",
            "superficie uso(ha)",
            "superficie uso ha",
            "sup riego(ha)",
            "sup riego ha",
            "superficie catastral (ha)",
            "superficie catastral ha",
        ),
    )

    parcel_data: dict[str, dict[str, Any]] = {}
    skipped_rows = 0
    duplicated_child_refcats = 0
    conflicting_duplicates = 0

    for row in sheet.iter_rows(min_row=2, values_only=True):
        raw_refcat = row[refcat_idx] if refcat_idx < len(row) else None
        refcat_poligono = normalize_refcat(raw_refcat)
        parent_refcat = parent_refcat_from_poligono(refcat_poligono)
        if not parent_refcat:
            skipped_rows += 1
            continue

        poligono, parcela = parse_poligono_parcela(parent_refcat)
        if poligono is None and poligono_idx is not None and poligono_idx < len(row):
            poligono = normalize_int(row[poligono_idx])
        if parcela is None and parcela_idx is not None and parcela_idx < len(row):
            parcela = normalize_int(row[parcela_idx])

        sector_num = None
        sector_txt = None
        if sector_idx is not None and sector_idx < len(row):
            sector_num, sector_txt = parse_excel_sector(row[sector_idx])

        paraje = None
        if paraje_idx is not None and paraje_idx < len(row):
            paraje = clean_client_text(row[paraje_idx])

        termino_municipal = None
        if termino_idx is not None and termino_idx < len(row):
            termino_municipal = clean_client_text(row[termino_idx])

        dimension_ha = None
        if dimension_idx is not None and dimension_idx < len(row):
            dimension_ha = normalize_float(row[dimension_idx])

        data = parcel_data.setdefault(
            parent_refcat,
            {
                "sector_num": sector_num,
                "sector": sector_txt,
                "paraje": paraje,
                "termino_municipal": termino_municipal,
                "poligono": poligono,
                "parcela": parcela,
                "child_dimensions": {},
            },
        )

        for field, value in (
            ("sector_num", sector_num),
            ("sector", sector_txt),
            ("paraje", paraje),
            ("termino_municipal", termino_municipal),
            ("poligono", poligono),
            ("parcela", parcela),
        ):
            if data.get(field) is None and value is not None:
                data[field] = value
            elif value is not None and data.get(field) not in (None, value):
                conflicting_duplicates += 1

        child_refcat = refcat_poligono or parent_refcat
        child_dimensions: dict[str, float | None] = data["child_dimensions"]
        if child_refcat in child_dimensions:
            duplicated_child_refcats += 1
            if dimension_ha is not None and child_dimensions[child_refcat] not in (None, dimension_ha):
                conflicting_duplicates += 1
            continue
        child_dimensions[child_refcat] = dimension_ha

    rows: dict[str, ParcelaRow] = {}
    for refcat, data in parcel_data.items():
        dimensions = [
            value for value in data["child_dimensions"].values() if value is not None
        ]
        dimension_ha = sum(dimensions) if dimensions else None
        rows[refcat] = ParcelaRow(
            refcat=refcat,
            area=(dimension_ha * 10000.0) if dimension_ha is not None else None,
            fecha_alta=None,
            fecha_baja=None,
            sector_num=data.get("sector_num"),
            sector=data.get("sector"),
            paraje=data.get("paraje"),
            termino_municipal=data.get("termino_municipal"),
            poligono=data.get("poligono"),
            parcela=data.get("parcela"),
            geometry_wkt=None,
        )

    return (
        rows,
        (
            f"Excel parcelas ge_parcelas: {excel_path.name}. refcat padre utilizables: {len(rows)} "
            f"(filas ignoradas: {skipped_rows}, refcat hijos duplicados: {duplicated_child_refcats}, "
            f"duplicadas conflictivas: {conflicting_duplicates})."
        ),
    )


def load_excel_poligonos_cultivo_rows(
    excel_path: Path | None,
) -> tuple[dict[str, PoligonoCultivoSourceRow], str]:
    if excel_path is None:
        return {}, "Aviso: no existe ficheros/usuariosParcelasUsos.xlsx. No se puede generar ge_poligonoscultivo desde Excel."

    workbook = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    header_row = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        return {}, f"Aviso: {excel_path.name} no tiene cabecera. No se puede generar ge_poligonoscultivo."

    headers: dict[str, int] = {}
    for i, cell in enumerate(header_row):
        normalized = normalize_excel_header(cell)
        if normalized and normalized not in headers:
            headers[normalized] = i

    refcat_idx = first_header_index(headers, ("refcat", "refcat poligono", "refcatpoligono"))
    if refcat_idx is None:
        return {}, (
            f"Aviso: {excel_path.name} no contiene columna refcat. "
            "No se puede generar ge_poligonoscultivo desde Excel."
        )

    subparcela_idx = first_header_index(headers, ("subparcela", "sub parcela", "subparce", "letra"))
    sector_idx = first_header_index(headers, ("sector",))
    dimension_idx = first_header_index(
        headers,
        (
            "superficie(ha)",
            "superficie ha",
            "superficie uso(ha)",
            "superficie uso ha",
            "sup riego(ha)",
            "sup riego ha",
            "superficie catastral (ha)",
            "superficie catastral ha",
        ),
    )
    cultivo_idx = first_header_index(headers, ("cultivo", "cultivo aprovechamiento", "cultivoAprovechamiento"))

    source_rows: dict[str, PoligonoCultivoSourceRow] = {}
    skipped_rows = 0
    duplicate_rows = 0
    conflicting_duplicates = 0

    for row in sheet.iter_rows(min_row=2, values_only=True):
        raw_refcat = row[refcat_idx] if refcat_idx < len(row) else None
        refcat_poligono = normalize_refcat(raw_refcat)
        if not refcat_poligono:
            skipped_rows += 1
            continue

        subparcela = None
        if subparcela_idx is not None and subparcela_idx < len(row):
            subparcela = normalize_subparcela(row[subparcela_idx])
        if len(refcat_poligono) == 14 and subparcela:
            refcat_poligono = build_refcat_poligono(refcat_poligono, subparcela)

        parent_refcat = parent_refcat_from_poligono(refcat_poligono)
        if not parent_refcat:
            skipped_rows += 1
            continue

        dimension_ha = None
        if dimension_idx is not None and dimension_idx < len(row):
            dimension_ha = normalize_float(row[dimension_idx])

        cultivo_aprovechamiento = None
        if cultivo_idx is not None and cultivo_idx < len(row):
            cultivo_aprovechamiento = clean_client_text(row[cultivo_idx])

        if not subparcela:
            subparcela = normalize_subparcela(refcat_poligono[14:]) if len(refcat_poligono) > 14 else None

        sector_num = None
        if sector_idx is not None and sector_idx < len(row):
            sector_num, _sector_txt = parse_excel_sector(row[sector_idx])

        incoming = PoligonoCultivoSourceRow(
            refcat_poligono=refcat_poligono,
            parent_refcat=parent_refcat,
            sector_num=sector_num,
            fecha_alta=None,
            fecha_baja=None,
            dimension_ha=dimension_ha,
            poligono_cat=subparcela,
            cultivo_aprovechamiento=cultivo_aprovechamiento,
            geometry_wkt=None,
        )

        existing = source_rows.get(refcat_poligono)
        if existing is not None:
            duplicate_rows += 1
            if (
                existing.dimension_ha != incoming.dimension_ha
                or existing.poligono_cat != incoming.poligono_cat
                or existing.cultivo_aprovechamiento != incoming.cultivo_aprovechamiento
                or existing.sector_num != incoming.sector_num
            ):
                conflicting_duplicates += 1
            continue

        source_rows[refcat_poligono] = incoming

    return (
        source_rows,
        (
            f"Excel poligonos cultivo: {excel_path.name}. refcat utilizables: {len(source_rows)} "
            f"(filas ignoradas: {skipped_rows}, duplicadas: {duplicate_rows}, "
            f"duplicadas conflictivas: {conflicting_duplicates})."
        ),
    )


def resolve_env_file(base_dir: Path) -> Path:
    candidates = [
        base_dir / ".env",
        base_dir.parent / ".env",
        Path.cwd() / ".env",
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    raise FileNotFoundError("No se encontro .env ni junto al sincronizador ni en la raiz del repositorio.")


def load_env(base_dir: Path) -> tuple[dict[str, Any], Path]:
    env_file = resolve_env_file(base_dir)
    env = dotenv_values(env_file)

    host = env.get("AZURE_MYSQL_HOST")
    user = env.get("AZURE_MYSQL_USER") or env.get("USUARIO")
    password = env.get("AZURE_MYSQL_PASSWORD") or env.get("CLAVE")
    if not host or not user or not password:
        raise ValueError(
            "Faltan variables en .env. Requiere AZURE_MYSQL_HOST y AZURE_MYSQL_USER/AZURE_MYSQL_PASSWORD."
        )

    env["_MYSQL_HOST"] = host
    env["_MYSQL_USER"] = user
    env["_MYSQL_PASSWORD"] = password
    return env, env_file


def build_ssl_config(env: dict[str, Any]) -> tuple[dict[str, Any] | None, str | None]:
    ssl_flag = str(env.get("AZURE_MYSQL_SSL", "")).strip().lower() in {"1", "true", "yes", "on"}
    if not ssl_flag:
        return None, None

    pem_value = str(env.get("PEM_CERTIFICATE_DDBB", "") or "").strip()
    if not pem_value:
        return {}, None

    if "BEGIN CERTIFICATE" in pem_value or "\\n" in pem_value:
        pem_text = pem_value.replace("\\n", "\n")
        fd, temp_path = tempfile.mkstemp(suffix=".pem", prefix="mysql_ca_")
        os.close(fd)
        Path(temp_path).write_text(pem_text, encoding="utf-8")
        return {"ca": temp_path}, temp_path

    return {"ca": pem_value}, None


def connect_mysql(env: dict[str, Any], database: str | None = None) -> tuple[pymysql.connections.Connection, str | None]:
    ssl_config, temp_pem = build_ssl_config(env)

    kwargs: dict[str, Any] = {
        "host": env["_MYSQL_HOST"],
        "port": int(env.get("AZURE_MYSQL_PORT", 3306)),
        "user": env["_MYSQL_USER"],
        "password": env["_MYSQL_PASSWORD"],
        "charset": "utf8mb4",
        "cursorclass": pymysql.cursors.DictCursor,
        "ssl": ssl_config,
    }
    if database:
        kwargs["database"] = database

    connection = pymysql.connect(**kwargs)
    return connection, temp_pem


def filter_parcela_rows_by_sectors(rows: dict[str, ParcelaRow], allowed_sectors: set[int]) -> dict[str, ParcelaRow]:
    return {
        refcat: row
        for refcat, row in rows.items()
        if row.sector_num is not None and row.sector_num in allowed_sectors
    }


def filter_poligonos_cultivo_by_sectors(
    rows: dict[str, PoligonoCultivoSourceRow], allowed_sectors: set[int]
) -> dict[str, PoligonoCultivoSourceRow]:
    return {
        refcat_poligono: row
        for refcat_poligono, row in rows.items()
        if row.sector_num is not None and row.sector_num in allowed_sectors
    }


def validate_schema_name(schema: str) -> str:
    if not IDENT_RE.fullmatch(schema):
        raise ValueError(f"Nombre de esquema invalido: {schema}")
    return schema


def fetch_available_hidrasmart_databases(env: dict[str, Any]) -> list[str]:
    conn = None
    temp_pem = None
    try:
        conn, temp_pem = connect_mysql(env)
        with conn.cursor() as cursor:
            cursor.execute("SHOW DATABASES LIKE 'hidrasmart_is_b%'")
            rows = cursor.fetchall()
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    values: list[str] = []
    for row in rows:
        db_name = next(iter(row.values()))
        if isinstance(db_name, str) and DB_NAME_PATTERN.fullmatch(db_name):
            values.append(db_name)
    return sorted(values)


def fetch_db_refcats_by_sectors(env: dict[str, Any], schema: str, allowed_sectors: set[int]) -> set[str]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    refcats: set[str] = set()

    if not allowed_sectors:
        return refcats

    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            sector_values = ", ".join(sql_string(f"SECTOR {sector}") for sector in sorted(allowed_sectors))
            cursor.execute(f"SELECT refCat FROM ge_parcelas WHERE sector IN ({sector_values})")
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refCat"))
                if refcat:
                    refcats.add(refcat)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return refcats


def fetch_db_parcela_ids(env: dict[str, Any], schema: str) -> set[int]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    ids: set[int] = set()
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute("SELECT idParcela FROM ge_parcelas")
            for row in cursor.fetchall():
                value = row.get("idParcela")
                try:
                    parcela_id = int(value)
                except (TypeError, ValueError):
                    continue
                if parcela_id > 0:
                    ids.add(parcela_id)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return ids


def fetch_db_refcats_without_paraje(env: dict[str, Any], schema: str) -> list[str]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    refcats: list[str] = []
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT refCat
                FROM ge_parcelas
                WHERE paraje IS NULL OR TRIM(paraje) = ''
                """
            )
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refCat"))
                if refcat:
                    refcats.append(refcat)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    # Mantener orden estable y sin duplicados.
    return list(dict.fromkeys(refcats))


def fetch_db_refcats_without_geometry(env: dict[str, Any], schema: str) -> list[str]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    refcats: list[str] = []

    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT refCat
                FROM ge_parcelas
                WHERE geometrygood IS NULL
                """
            )
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refCat"))
                if refcat:
                    refcats.append(refcat)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return list(dict.fromkeys(refcats))


def fetch_db_refcat_poligono_for_cultivo(
    env: dict[str, Any], schema: str, only_missing: bool
) -> list[str]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    refcats: list[str] = []
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            if only_missing:
                cursor.execute(
                    """
                    SELECT refcatPoligono
                    FROM ge_poligonoscultivo
                    WHERE cultivoAprovechamiento IS NULL OR TRIM(cultivoAprovechamiento) = ''
                    """
                )
            else:
                cursor.execute("SELECT refcatPoligono FROM ge_poligonoscultivo")
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refcatPoligono"))
                if refcat:
                    refcats.append(refcat)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()
    return list(dict.fromkeys(refcats))


def fetch_aw_clientes_ids(env: dict[str, Any]) -> tuple[str, set[int]]:
    conn = None
    temp_pem = None
    schema_name = ""
    ids: set[int] = set()
    try:
        conn, temp_pem = connect_mysql(env)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT TABLE_SCHEMA
                FROM information_schema.TABLES
                WHERE TABLE_NAME = 'aw_clientes'
                ORDER BY (TABLE_SCHEMA = 'hidrasmart_is') DESC, TABLE_SCHEMA ASC
                LIMIT 1
                """
            )
            row = cursor.fetchone()
            if not row:
                raise ValueError("No existe la tabla aw_clientes en ninguna base de datos accesible.")
            schema_name = str(row.get("TABLE_SCHEMA") or "").strip()
            if not schema_name:
                raise ValueError("No se pudo resolver el esquema de aw_clientes.")

            cursor.execute(f"SELECT idCliente FROM {validate_schema_name(schema_name)}.aw_clientes")
            for item in cursor.fetchall():
                value = item.get("idCliente")
                try:
                    client_id = int(value)
                except (TypeError, ValueError):
                    continue
                if client_id > 0:
                    ids.add(client_id)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return schema_name, ids


def fetch_aw_clientes_rows(env: dict[str, Any]) -> tuple[str, dict[int, AwClienteSyncRow]]:
    conn = None
    temp_pem = None
    schema_name = ""
    rows_map: dict[int, AwClienteSyncRow] = {}
    try:
        conn, temp_pem = connect_mysql(env)
        with conn.cursor() as cursor:
            cursor.execute(
                """
                SELECT TABLE_SCHEMA
                FROM information_schema.TABLES
                WHERE TABLE_NAME = 'aw_clientes'
                ORDER BY (TABLE_SCHEMA = 'hidrasmart_is') DESC, TABLE_SCHEMA ASC
                LIMIT 1
                """
            )
            row = cursor.fetchone()
            if not row:
                raise ValueError("No existe la tabla aw_clientes en ninguna base de datos accesible.")
            schema_name = str(row.get("TABLE_SCHEMA") or "").strip()
            if not schema_name:
                raise ValueError("No se pudo resolver el esquema de aw_clientes.")

            cursor.execute(
                f"""
                SELECT
                    idCliente, nombre, apellidos, dni, telefono, segundoTelefono, movil, email,
                    dirCodigoPostal, dirLocalidad, dirNumero, dirTipo, dirNombre, dirBloque, dirEscalera, dirPiso,
                    SAT, idContable, formaPago, cuentaCorriente, gruposGestion, comentarios, votos
                FROM {validate_schema_name(schema_name)}.aw_clientes
                """
            )
            for db_row in cursor.fetchall():
                normalized = build_aw_cliente_sync_row(
                    id_cliente=db_row.get("idCliente"),
                    nombre=db_row.get("nombre"),
                    apellidos=db_row.get("apellidos"),
                    dni=db_row.get("dni"),
                    telefono=db_row.get("telefono"),
                    segundo_telefono=db_row.get("segundoTelefono"),
                    movil=db_row.get("movil"),
                    email=db_row.get("email"),
                    dir_codigo_postal=db_row.get("dirCodigoPostal"),
                    dir_localidad=db_row.get("dirLocalidad"),
                    dir_numero=db_row.get("dirNumero"),
                    dir_tipo=db_row.get("dirTipo"),
                    dir_nombre=db_row.get("dirNombre"),
                    dir_bloque=db_row.get("dirBloque"),
                    dir_escalera=db_row.get("dirEscalera"),
                    dir_piso=db_row.get("dirPiso"),
                    sat=db_row.get("SAT"),
                    id_contable=db_row.get("idContable"),
                    forma_pago=db_row.get("formaPago"),
                    cuenta_corriente=db_row.get("cuentaCorriente"),
                    grupos_gestion=db_row.get("gruposGestion"),
                    comentarios=db_row.get("comentarios"),
                    votos=db_row.get("votos"),
                )
                if normalized is not None:
                    rows_map[normalized.id_cliente] = normalized
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return schema_name, rows_map


def fetch_db_parcela_key_to_refcats(env: dict[str, Any], schema: str) -> dict[tuple[int, int], set[str]]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    mapping: dict[tuple[int, int], set[str]] = defaultdict(set)
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute("SELECT refCat, poligono, parcela FROM ge_parcelas")
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refCat"))
                poligono = normalize_int(row.get("poligono"))
                parcela = normalize_int(row.get("parcela"))
                if not refcat or poligono is None or parcela is None:
                    continue
                mapping[(poligono, parcela)].add(refcat)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return dict(mapping)


def fetch_db_parcela_cliente_map(env: dict[str, Any], schema: str) -> dict[tuple[str, int], int | None]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    mapping: dict[tuple[str, int], int | None] = {}
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute("SELECT refCat, idCliente, porcentajePropiedad FROM parcela_cliente")
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refCat"))
                try:
                    id_cliente = int(row.get("idCliente"))
                except (TypeError, ValueError):
                    continue
                porcentaje_raw = row.get("porcentajePropiedad")
                porcentaje = int(porcentaje_raw) if porcentaje_raw is not None else None
                if refcat and id_cliente > 0:
                    mapping[(refcat, id_cliente)] = porcentaje
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return mapping


def build_poligono_key(refcat_poligono: Any) -> tuple[int, int, str] | None:
    refcat = normalize_refcat(refcat_poligono)
    if not refcat:
        return None
    parent_refcat = parent_refcat_from_poligono(refcat)
    poligono, parcela = parse_poligono_parcela(parent_refcat)
    if poligono is None or parcela is None:
        return None
    # En BBDD hay muchos refcatPoligono de 14 chars (sin sufijo).
    # Para cruce con Excel se consideran subparcela base "A".
    subparcela = normalize_subparcela(refcat[14:]) if len(refcat) > 14 else "A"
    if not subparcela:
        return None
    return poligono, parcela, subparcela


def fetch_db_poligono_key_to_refcats(env: dict[str, Any], schema: str) -> dict[tuple[int, int, str], set[str]]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    mapping: dict[tuple[int, int, str], set[str]] = defaultdict(set)
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute("SELECT refcatPoligono FROM ge_poligonoscultivo")
            for row in cursor.fetchall():
                refcat_poligono = normalize_refcat(row.get("refcatPoligono"))
                key = build_poligono_key(refcat_poligono)
                if key is None:
                    continue
                mapping[key].add(refcat_poligono)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return dict(mapping)


def fetch_db_poligono_cliente_map(env: dict[str, Any], schema: str) -> dict[tuple[str, int], int | None]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    mapping: dict[tuple[str, int], int | None] = {}
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute("SELECT refcatPoligono, idCliente, porcentajePropiedad FROM poligono_cliente")
            for row in cursor.fetchall():
                refcat_poligono = normalize_refcat(row.get("refcatPoligono"))
                try:
                    id_cliente = int(row.get("idCliente"))
                except (TypeError, ValueError):
                    continue
                porcentaje_raw = row.get("porcentajePropiedad")
                porcentaje = int(porcentaje_raw) if porcentaje_raw is not None else None
                if refcat_poligono and id_cliente > 0:
                    mapping[(refcat_poligono, id_cliente)] = porcentaje
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return mapping


def allocate_free_ids(used_ids: set[int], count: int) -> list[int]:
    assigned: list[int] = []
    candidate = 1
    while len(assigned) < count:
        if candidate not in used_ids:
            assigned.append(candidate)
            used_ids.add(candidate)
        candidate += 1
    return assigned


def fetch_db_parent_refcats(env: dict[str, Any], schema: str) -> set[str]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    refcats: set[str] = set()
    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            cursor.execute("SELECT refCat FROM ge_parcelas")
            for row in cursor.fetchall():
                refcat = normalize_refcat(row.get("refCat"))
                if refcat:
                    refcats.add(refcat)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return refcats


def fetch_db_poligono_refcats(
    env: dict[str, Any], schema: str, allowed_sectors: set[int]
) -> set[str]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    refcats: set[str] = set()

    if not allowed_sectors:
        return refcats

    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            sector_values = ", ".join(sql_string(f"SECTOR {sector}") for sector in sorted(allowed_sectors))
            cursor.execute(
                f"""
                SELECT pc.refcatPoligono
                FROM ge_poligonoscultivo pc
                JOIN ge_parcelas p ON p.refCat = LEFT(pc.refcatPoligono, 14)
                WHERE p.sector IN ({sector_values})
                """
            )
            for row in cursor.fetchall():
                refcat_poligono = normalize_refcat(row.get("refcatPoligono"))
                if refcat_poligono:
                    refcats.add(refcat_poligono)
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return refcats


def build_insert_parcelas_sql(
    schema: str,
    missing_refcats: list[str],
    source_rows: dict[str, ParcelaRow],
    assigned_ids: list[int],
) -> str:
    statements: list[str] = []
    schema = validate_schema_name(schema)
    if len(assigned_ids) != len(missing_refcats):
        raise ValueError("La cantidad de idParcela asignados no coincide con los INSERT a generar.")

    for refcat, parcela_id in zip(missing_refcats, assigned_ids):
        row = source_rows[refcat]
        columns = ["idParcela", "refCat", "provisional", "sector", "paraje", "terminoMunicipal"]
        values = [
            str(parcela_id),
            sql_string(row.refcat),
            "0",
            sql_string(row.sector),
            sql_string(row.paraje),
            sql_string(normalize_termino_municipal(row.termino_municipal)),
        ]

        optional_values = [
            ("dimension", sql_number(to_hectares(row.area))),
            ("fechaAlta", sql_date(row.fecha_alta)),
            ("fechaBaja", sql_date(row.fecha_baja)),
            ("poligono", sql_number(row.poligono)),
            ("parcela", sql_number(row.parcela)),
            ("geometrygood", sql_geometry(row.geometry_wkt)),
        ]
        for col, val in optional_values:
            if val != "NULL":
                columns.append(col)
                values.append(val)

        statements.append(
            f"INSERT INTO {schema}.ge_parcelas ({', '.join(columns)}) VALUES ({', '.join(values)});"
        )

    return "\n".join(statements)


def build_update_parcelas_sql(
    schema: str,
    db_refcats: list[str],
    source_rows: dict[str, ParcelaRow],
    allowed_sectors: set[int],
) -> str:
    statements: list[str] = []
    schema = validate_schema_name(schema)

    for refcat in db_refcats:
        row = source_rows.get(refcat)
        if row is None:
            continue

        set_parts = [
            "provisional = 0",
            f"sector = {sql_string(row.sector)}",
            f"paraje = {sql_string(row.paraje)}",
            f"terminoMunicipal = {sql_string(normalize_termino_municipal(row.termino_municipal))}",
        ]
        optional_sets = [
            ("dimension", sql_number(to_hectares(row.area))),
            ("fechaAlta", sql_date(row.fecha_alta)),
            ("fechaBaja", sql_date(row.fecha_baja)),
            ("poligono", sql_number(row.poligono)),
            ("parcela", sql_number(row.parcela)),
            ("geometrygood", sql_geometry(row.geometry_wkt)),
        ]
        for col, val in optional_sets:
            if val != "NULL":
                set_parts.append(f"{col} = {val}")

        statements.append(
            f"UPDATE {schema}.ge_parcelas "
            f"SET {', '.join(set_parts)} "
            f"WHERE refCat = {sql_string(refcat)};"
        )

    return "\n".join(statements)


def build_delete_parcelas_sql(schema: str, db_only_refcats: list[str], allowed_sectors: set[int]) -> str:
    schema = validate_schema_name(schema)
    statements = [
        f"DELETE FROM {schema}.ge_parcelas WHERE refCat = {sql_string(refcat)};"
        for refcat in db_only_refcats
    ]
    return "\n".join(statements)


def build_update_parcela_geometry_sql(
    schema: str,
    refcat: str,
    geometry_wkt: str,
    fecha_alta: str | None,
) -> str:
    schema = validate_schema_name(schema)
    set_parts = [f"geometrygood = {sql_geometry(geometry_wkt)}"]
    if fecha_alta:
        set_parts.append(f"fechaAlta = {sql_string(fecha_alta)}")
    return (
        f"UPDATE {schema}.ge_parcelas "
        f"SET {', '.join(set_parts)} "
        f"WHERE refCat = {sql_string(refcat)} AND geometrygood IS NULL;"
    )


def build_insert_poligonos_sql(
    schema: str, missing_refcats: list[str], source_rows: dict[str, PoligonoCultivoSourceRow]
) -> str:
    statements: list[str] = []
    schema = validate_schema_name(schema)

    for refcat_poligono in missing_refcats:
        row = source_rows[refcat_poligono]
        columns = [
            "refcatPoligono",
            "fechaAlta",
            "geometrygood",
            "cultivoAprovechamiento",
            "poligonoCat",
        ]
        values = [
            sql_string(row.refcat_poligono),
            sql_parent_fecha_alta(schema, row),
            sql_parent_geometry(schema, row),
            sql_string(row.cultivo_aprovechamiento),
            sql_string(row.poligono_cat),
        ]

        optional_values = [
            ("fechaBaja", sql_date(row.fecha_baja)),
            ("dimension", sql_number(row.dimension_ha)),
        ]
        for col, val in optional_values:
            if val != "NULL":
                columns.append(col)
                values.append(val)

        statements.append(
            f"INSERT IGNORE INTO {schema}.ge_poligonoscultivo ({', '.join(columns)}) "
            f"SELECT {', '.join(values)} "
            f"WHERE EXISTS ("
            f"SELECT 1 FROM {schema}.ge_parcelas p "
            f"WHERE p.refCat = {sql_string(row.parent_refcat)}"
            f") AND NOT EXISTS ("
            f"SELECT 1 FROM {schema}.ge_poligonoscultivo existing "
            f"WHERE existing.refcatPoligono = {sql_string(row.refcat_poligono)}"
            f");"
        )

    return "\n".join(statements)


def build_update_poligonos_sql(
    schema: str,
    db_refcats: list[str],
    source_rows: dict[str, PoligonoCultivoSourceRow],
) -> str:
    statements: list[str] = []
    schema = validate_schema_name(schema)

    for refcat_poligono in db_refcats:
        row = source_rows.get(refcat_poligono)
        if row is None:
            continue

        set_parts: list[str] = []
        set_parts.append(f"fechaAlta = {sql_parent_fecha_alta(schema, row)}")
        optional_sets = [
            ("fechaBaja", sql_date(row.fecha_baja)),
            ("dimension", sql_number(row.dimension_ha)),
        ]
        for col, val in optional_sets:
            if val != "NULL":
                set_parts.append(f"{col} = {val}")
        set_parts.append(f"poligonoCat = {sql_string(row.poligono_cat)}")
        set_parts.append("cultivoAprovechamiento = NULL")
        set_parts.append(f"geometrygood = {sql_parent_geometry(schema, row)}")
        if not set_parts:
            continue

        statements.append(
            f"UPDATE IGNORE {schema}.ge_poligonoscultivo "
            f"SET {', '.join(set_parts)} "
            f"WHERE refcatPoligono = {sql_string(refcat_poligono)};"
        )

    return "\n".join(statements)


def build_delete_poligonos_sql(schema: str, db_only_refcats: list[str]) -> str:
    schema = validate_schema_name(schema)
    statements = [
        (
            f"DELETE IGNORE FROM {schema}.ge_poligonoscultivo "
            f"WHERE refcatPoligono = {sql_string(refcat_poligono)} "
            f"AND NOT EXISTS ("
            f"SELECT 1 FROM {schema}.parcela_poligono pp "
            f"WHERE pp.refcatPoligono = {sql_string(refcat_poligono)}"
            f") AND NOT EXISTS ("
            f"SELECT 1 FROM {schema}.poligono_cliente pc "
            f"WHERE pc.refcatPoligono = {sql_string(refcat_poligono)}"
            f");"
        )
        for refcat_poligono in db_only_refcats
    ]
    return "\n".join(statements)


def fetch_db_parcela_poligono_map(
    env: dict[str, Any], schema: str, allowed_sectors: set[int]
) -> dict[str, str]:
    validate_schema_name(schema)
    conn = None
    temp_pem = None
    mapping: dict[str, str] = {}

    if not allowed_sectors:
        return mapping

    try:
        conn, temp_pem = connect_mysql(env, database=schema)
        with conn.cursor() as cursor:
            sector_values = ", ".join(sql_string(f"SECTOR {sector}") for sector in sorted(allowed_sectors))
            cursor.execute(
                f"""
                SELECT pp.refcatPoligono, pp.refcatParcela
                FROM parcela_poligono pp
                JOIN ge_parcelas p ON p.refCat = pp.refcatParcela
                WHERE p.sector IN ({sector_values})
                """
            )
            for row in cursor.fetchall():
                refcat_poligono = normalize_refcat(row.get("refcatPoligono"))
                refcat_parcela = normalize_refcat(row.get("refcatParcela"))
                if refcat_poligono:
                    mapping[refcat_poligono] = refcat_parcela
    finally:
        if conn is not None:
            conn.close()
        if temp_pem and Path(temp_pem).exists():
            Path(temp_pem).unlink()

    return mapping


def build_insert_parcela_poligono_sql(
    schema: str, missing_refcats: list[str], source_map: dict[str, str]
) -> str:
    schema = validate_schema_name(schema)
    statements = [
        (
            f"INSERT IGNORE INTO {schema}.parcela_poligono (refcatPoligono, refcatParcela) "
            f"SELECT {sql_string(refcat_poligono)}, {sql_string(source_map[refcat_poligono])} "
            f"WHERE EXISTS ("
            f"SELECT 1 FROM {schema}.ge_poligonoscultivo pc "
            f"WHERE pc.refcatPoligono = {sql_string(refcat_poligono)}"
            f") AND EXISTS ("
            f"SELECT 1 FROM {schema}.ge_parcelas p "
            f"WHERE p.refCat = {sql_string(source_map[refcat_poligono])}"
            f") AND NOT EXISTS ("
            f"SELECT 1 FROM {schema}.parcela_poligono existing "
            f"WHERE existing.refcatPoligono = {sql_string(refcat_poligono)}"
            f");"
        )
        for refcat_poligono in missing_refcats
    ]
    return "\n".join(statements)


def build_update_parcela_poligono_sql(
    schema: str,
    common_refcats: list[str],
    source_map: dict[str, str],
) -> str:
    schema = validate_schema_name(schema)
    statements = [
        (
            f"UPDATE IGNORE {schema}.parcela_poligono "
            f"SET refcatPoligono = {sql_string(refcat_poligono)}, "
            f"refcatParcela = {sql_string(source_map[refcat_poligono])} "
            f"WHERE refcatPoligono = {sql_string(refcat_poligono)} "
            f"AND EXISTS ("
            f"SELECT 1 FROM {schema}.ge_poligonoscultivo pc "
            f"WHERE pc.refcatPoligono = {sql_string(refcat_poligono)}"
            f") AND EXISTS ("
            f"SELECT 1 FROM {schema}.ge_parcelas p "
            f"WHERE p.refCat = {sql_string(source_map[refcat_poligono])}"
            f");"
        )
        for refcat_poligono in common_refcats
    ]
    return "\n".join(statements)


def build_delete_parcela_poligono_sql(schema: str, db_only_refcats: list[str]) -> str:
    schema = validate_schema_name(schema)
    statements = [
        f"DELETE IGNORE FROM {schema}.parcela_poligono WHERE refcatPoligono = {sql_string(refcat_poligono)};"
        for refcat_poligono in db_only_refcats
    ]
    return "\n".join(statements)


def build_insert_parcela_cliente_sql(
    schema: str,
    aw_schema: str,
    missing_pairs: list[tuple[str, int]],
    source_map: dict[tuple[str, int], int | None],
) -> str:
    schema = validate_schema_name(schema)
    aw_schema = validate_schema_name(aw_schema)
    statements = [
        (
            f"INSERT IGNORE INTO {schema}.parcela_cliente "
            f"(refCat, idCliente, porcentajePropiedad) "
            f"SELECT {sql_string(refcat)}, {client_id}, {sql_number(source_map[(refcat, client_id)])} "
            f"WHERE EXISTS ("
            f"SELECT 1 FROM {schema}.ge_parcelas p "
            f"WHERE p.refCat = {sql_string(refcat)}"
            f") AND EXISTS ("
            f"SELECT 1 FROM {aw_schema}.aw_clientes c "
            f"WHERE c.idCliente = {client_id}"
            f") AND NOT EXISTS ("
            f"SELECT 1 FROM {schema}.parcela_cliente existing "
            f"WHERE existing.refCat = {sql_string(refcat)} "
            f"AND existing.idCliente = {client_id}"
            f");"
        )
        for refcat, client_id in missing_pairs
    ]
    return "\n".join(statements)


def build_update_parcela_cliente_sql(
    schema: str,
    update_pairs: list[tuple[str, int]],
    source_map: dict[tuple[str, int], int | None],
) -> str:
    schema = validate_schema_name(schema)
    statements = [
        (
            f"UPDATE {schema}.parcela_cliente "
            f"SET porcentajePropiedad = {sql_number(source_map[(refcat, client_id)])} "
            f"WHERE refCat = {sql_string(refcat)} AND idCliente = {client_id};"
        )
        for refcat, client_id in update_pairs
    ]
    return "\n".join(statements)


def build_delete_parcela_cliente_sql(schema: str, delete_pairs: list[tuple[str, int]]) -> str:
    schema = validate_schema_name(schema)
    statements = [
        (
            f"DELETE FROM {schema}.parcela_cliente "
            f"WHERE refCat = {sql_string(refcat)} AND idCliente = {client_id};"
        )
        for refcat, client_id in delete_pairs
    ]
    return "\n".join(statements)


def build_insert_poligono_cliente_sql(
    schema: str,
    aw_schema: str,
    missing_pairs: list[tuple[str, int]],
    source_map: dict[tuple[str, int], int | None],
) -> str:
    schema = validate_schema_name(schema)
    aw_schema = validate_schema_name(aw_schema)
    statements = [
        (
            f"INSERT IGNORE INTO {schema}.poligono_cliente "
            f"(refcatPoligono, idCliente, porcentajePropiedad) "
            f"SELECT {sql_string(refcat_poligono)}, {client_id}, "
            f"{sql_number(source_map[(refcat_poligono, client_id)])} "
            f"WHERE EXISTS ("
            f"SELECT 1 FROM {schema}.ge_poligonoscultivo pc "
            f"WHERE pc.refcatPoligono = {sql_string(refcat_poligono)}"
            f") AND EXISTS ("
            f"SELECT 1 FROM {aw_schema}.aw_clientes c "
            f"WHERE c.idCliente = {client_id}"
            f") AND NOT EXISTS ("
            f"SELECT 1 FROM {schema}.poligono_cliente existing "
            f"WHERE existing.refcatPoligono = {sql_string(refcat_poligono)} "
            f"AND existing.idCliente = {client_id}"
            f");"
        )
        for refcat_poligono, client_id in missing_pairs
    ]
    return "\n".join(statements)


def build_update_poligono_cliente_sql(
    schema: str,
    update_pairs: list[tuple[str, int]],
    source_map: dict[tuple[str, int], int | None],
) -> str:
    schema = validate_schema_name(schema)
    statements = [
        (
            f"UPDATE {schema}.poligono_cliente "
            f"SET porcentajePropiedad = {sql_number(source_map[(refcat_poligono, client_id)])} "
            f"WHERE refcatPoligono = {sql_string(refcat_poligono)} AND idCliente = {client_id};"
        )
        for refcat_poligono, client_id in update_pairs
    ]
    return "\n".join(statements)


def build_delete_poligono_cliente_sql(schema: str, delete_pairs: list[tuple[str, int]]) -> str:
    schema = validate_schema_name(schema)
    statements = [
        (
            f"DELETE FROM {schema}.poligono_cliente "
            f"WHERE refcatPoligono = {sql_string(refcat_poligono)} AND idCliente = {client_id};"
        )
        for refcat_poligono, client_id in delete_pairs
    ]
    return "\n".join(statements)


def build_insert_aw_clientes_sql(
    schema: str,
    missing_ids: list[int],
    source_map: dict[int, AwClienteSyncRow],
) -> str:
    schema = validate_schema_name(schema)
    statements: list[str] = []
    columns = [
        "idCliente",
        "nombre",
        "apellidos",
        "dni",
        "telefono",
        "segundoTelefono",
        "movil",
        "email",
        "fechaAlta",
        "fechaBaja",
        "dirCodigoPostal",
        "dirLocalidad",
        "dirNumero",
        "dirTipo",
        "dirNombre",
        "dirBloque",
        "dirEscalera",
        "dirPiso",
        "SAT",
        "idContable",
        "formaPago",
        "cuentaCorriente",
        "gruposGestion",
        "comentarios",
        "votos",
    ]
    for client_id in missing_ids:
        row = source_map[client_id]
        values = [
            str(row.id_cliente),
            sql_string(row.nombre),
            sql_string(row.apellidos),
            sql_string(row.dni),
            sql_string(row.telefono),
            sql_string(row.segundo_telefono),
            sql_string(row.movil),
            sql_string(row.email),
            "CURDATE()",
            "NULL",
            sql_number(row.dir_codigo_postal),
            sql_string(row.dir_localidad),
            sql_number(row.dir_numero),
            sql_string(row.dir_tipo),
            sql_string(row.dir_nombre),
            sql_string(row.dir_bloque),
            sql_string(row.dir_escalera),
            sql_string(row.dir_piso),
            sql_number(row.sat),
            sql_number(row.id_contable),
            sql_string(row.forma_pago),
            sql_string(row.cuenta_corriente),
            sql_string(row.grupos_gestion),
            sql_string(row.comentarios),
            sql_number(row.votos),
        ]
        statements.append(
            f"INSERT INTO {schema}.aw_clientes ({', '.join(columns)}) VALUES ({', '.join(values)});"
        )
    return "\n".join(statements)


def build_update_aw_clientes_sql(
    schema: str,
    source_ids: list[int],
    source_map: dict[int, AwClienteSyncRow],
) -> str:
    schema = validate_schema_name(schema)
    statements: list[str] = []
    for client_id in source_ids:
        row = source_map[client_id]
        set_parts = [
            f"nombre = {sql_string(row.nombre)}",
            f"apellidos = {sql_string(row.apellidos)}",
            f"dni = {sql_string(row.dni)}",
            f"telefono = {sql_string(row.telefono)}",
            f"segundoTelefono = {sql_string(row.segundo_telefono)}",
            f"movil = {sql_string(row.movil)}",
            f"email = {sql_string(row.email)}",
            "fechaBaja = NULL",
            f"dirCodigoPostal = {sql_number(row.dir_codigo_postal)}",
            f"dirLocalidad = {sql_string(row.dir_localidad)}",
            f"dirNumero = {sql_number(row.dir_numero)}",
            f"dirTipo = {sql_string(row.dir_tipo)}",
            f"dirNombre = {sql_string(row.dir_nombre)}",
            f"dirBloque = {sql_string(row.dir_bloque)}",
            f"dirEscalera = {sql_string(row.dir_escalera)}",
            f"dirPiso = {sql_string(row.dir_piso)}",
            f"SAT = {sql_number(row.sat)}",
            f"idContable = {sql_number(row.id_contable)}",
            f"formaPago = {sql_string(row.forma_pago)}",
            f"cuentaCorriente = {sql_string(row.cuenta_corriente)}",
            f"gruposGestion = {sql_string(row.grupos_gestion)}",
            f"comentarios = {sql_string(row.comentarios)}",
            f"votos = {sql_number(row.votos)}",
        ]
        statements.append(
            f"UPDATE {schema}.aw_clientes SET {', '.join(set_parts)} WHERE idCliente = {client_id};"
        )
    return "\n".join(statements)


def build_delete_aw_clientes_sql(schema: str, delete_ids: list[int]) -> str:
    schema = validate_schema_name(schema)
    statements = [f"DELETE FROM {schema}.aw_clientes WHERE idCliente = {client_id};" for client_id in delete_ids]
    return "\n".join(statements)


class ParcelasSyncApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Excel a BBDD - Generador SQL")
        self.geometry("1500x930")
        self._sql_panels: dict[tk.Text, ttk.LabelFrame] = {}
        self._sql_panel_titles: dict[tk.Text, str] = {}

        self.base_dir = Path(__file__).resolve().parents[3] / "SHP a BBDD"

        self.env, self.env_file = load_env(self.base_dir)
        self.excel_relaciones_path = resolve_optional_excel_file(self.base_dir)
        self.excel_path = self.excel_relaciones_path
        self.excel_aw_clientes_path = resolve_optional_excel_clientes_file(self.base_dir)
        self.origen_datos_var = tk.StringVar(value="SHP")
        self.shp_parcelas_rows, self.shp_parcelas_status = load_shp_parcelas_rows(self.base_dir)
        self.shp_poligonos_cultivo_rows, self.shp_poligonos_cultivo_status = (
            load_shp_poligonos_cultivo_rows(self.base_dir)
        )
        self.excel_parcelas_rows, self.excel_parcelas_status = load_excel_parcelas_rows(self.excel_path)
        self.excel_cliente_parcela_map, self.excel_cliente_parcela_status = load_excel_cliente_parcela_relations(
            self.excel_relaciones_path
        )
        self.excel_poligono_cliente_map, self.excel_poligono_cliente_status = (
            load_excel_poligono_cliente_relations(self.excel_relaciones_path)
        )
        self.excel_aw_clientes_map, self.excel_aw_clientes_status = load_excel_clientes_rows(
            self.excel_aw_clientes_path
        )
        self.excel_poligonos_cultivo_rows, self.excel_poligonos_cultivo_status = (
            load_excel_poligonos_cultivo_rows(self.excel_relaciones_path)
        )
        self._worker_running = False

        self._build_ui()
        self.refresh_databases()

    def _reload_excel_parcelas_sources(self, excel_path: Path | None) -> None:
        self.excel_path = excel_path
        self.excel_parcelas_rows, self.excel_parcelas_status = load_excel_parcelas_rows(self.excel_path)
        # Las relaciones cliente-parcela/subparcela siempre salen del Excel fijo usuariosParcelasUsos.xlsx.
        self.excel_relaciones_path = resolve_optional_excel_file(self.base_dir)
        (
            self.excel_cliente_parcela_map,
            self.excel_cliente_parcela_status,
        ) = load_excel_cliente_parcela_relations(self.excel_relaciones_path)
        (
            self.excel_poligono_cliente_map,
            self.excel_poligono_cliente_status,
        ) = load_excel_poligono_cliente_relations(self.excel_relaciones_path)
        (
            self.excel_poligonos_cultivo_rows,
            self.excel_poligonos_cultivo_status,
        ) = load_excel_poligonos_cultivo_rows(self.excel_relaciones_path)

    def _reload_excel_clientes_sources(self, excel_path: Path | None) -> None:
        self.excel_aw_clientes_path = excel_path
        self.excel_aw_clientes_map, self.excel_aw_clientes_status = load_excel_clientes_rows(
            self.excel_aw_clientes_path
        )

    def _pick_excel_file(self, *, title: str, current_path: Path | None) -> Path | None:
        initial_dir = str(current_path.parent if current_path is not None else self.base_dir.parent / "ficheros")
        selected = filedialog.askopenfilename(
            title=title,
            initialdir=initial_dir,
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls"), ("Todos", "*.*")],
        )
        if not selected:
            return None
        return Path(selected).resolve()

    def select_excel_parcelas_file(self) -> None:
        selected = self._pick_excel_file(
            title="Seleccionar Excel de parcelas/relaciones cliente-parcela",
            current_path=self.excel_path,
        )
        if selected is None:
            return

        previous_path = self.excel_path
        previous_excel_parcelas_rows = self.excel_parcelas_rows
        previous_excel_parcelas_status = self.excel_parcelas_status
        previous_rel_map = self.excel_cliente_parcela_map
        previous_rel_status = self.excel_cliente_parcela_status
        previous_rel_poligono_map = self.excel_poligono_cliente_map
        previous_rel_poligono_status = self.excel_poligono_cliente_status
        previous_poligonos_cultivo_rows = self.excel_poligonos_cultivo_rows
        previous_poligonos_cultivo_status = self.excel_poligonos_cultivo_status

        try:
            self._reload_excel_parcelas_sources(selected)
        except Exception as exc:
            self.excel_path = previous_path
            self.excel_parcelas_rows = previous_excel_parcelas_rows
            self.excel_parcelas_status = previous_excel_parcelas_status
            self.excel_cliente_parcela_map = previous_rel_map
            self.excel_cliente_parcela_status = previous_rel_status
            self.excel_poligono_cliente_map = previous_rel_poligono_map
            self.excel_poligono_cliente_status = previous_rel_poligono_status
            self.excel_poligonos_cultivo_rows = previous_poligonos_cultivo_rows
            self.excel_poligonos_cultivo_status = previous_poligonos_cultivo_status
            messagebox.showerror("Error leyendo Excel", f"No se pudo cargar {selected.name}:\n{exc}")
            return

        self.origen_datos_var.set("Excel")
        self._refresh_status(extra=f"Excel parcelas seleccionado: {selected}")

    def select_excel_clientes_file(self) -> None:
        selected = self._pick_excel_file(
            title="Seleccionar Excel de clientes (aw_clientes)",
            current_path=self.excel_aw_clientes_path,
        )
        if selected is None:
            return

        previous_path = self.excel_aw_clientes_path
        previous_map = self.excel_aw_clientes_map
        previous_status = self.excel_aw_clientes_status
        try:
            self._reload_excel_clientes_sources(selected)
        except Exception as exc:
            self.excel_aw_clientes_path = previous_path
            self.excel_aw_clientes_map = previous_map
            self.excel_aw_clientes_status = previous_status
            messagebox.showerror("Error leyendo Excel", f"No se pudo cargar {selected.name}:\n{exc}")
            return

        self._refresh_status(extra=f"Excel clientes seleccionado: {selected}")

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        top = ttk.Frame(self, padding=10)
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(1, weight=1)

        ttk.Label(top, text="Base de datos hidrasmart:").grid(row=0, column=0, sticky="w", padx=(0, 8))

        self.db_combo = ttk.Combobox(top, state="readonly")
        self.db_combo.grid(row=0, column=1, sticky="ew")

        self.btn_recargar = ttk.Button(top, text="Recargar BBDD", command=self.refresh_databases)
        self.btn_recargar.grid(
            row=0, column=2, padx=(8, 0)
        )
        self.btn_generar_ambos = ttk.Button(top, text="Generar SQL Todo", command=self.generate_all_sql)
        self.btn_generar_ambos.grid(
            row=0, column=3, padx=(8, 0)
        )
        self.btn_consultar_faltantes = ttk.Button(top, text="Consultar faltantes", command=self.consultar_faltantes_paraje)
        self.btn_consultar_faltantes.grid(
            row=0, column=4, padx=(8, 0)
        )
        self.btn_excel_parcelas = ttk.Button(
            top, text="Excel parcelas...", command=self.select_excel_parcelas_file
        )
        self.btn_excel_parcelas.grid(row=0, column=5, padx=(8, 0))
        self.btn_excel_clientes = ttk.Button(
            top, text="Excel clientes...", command=self.select_excel_clientes_file
        )
        self.btn_excel_clientes.grid(row=0, column=6, padx=(8, 0))
        ttk.Label(top, text="Origen:").grid(row=0, column=7, sticky="e", padx=(8, 4))
        self.origen_datos_combo = ttk.Combobox(
            top,
            state="readonly",
            textvariable=self.origen_datos_var,
            values=("SHP", "Excel"),
            width=8,
        )
        self.origen_datos_combo.grid(row=0, column=8, sticky="w")
        self.origen_datos_combo.bind("<<ComboboxSelected>>", lambda _event: self._refresh_status())

        self.status_var = tk.StringVar(value="")
        ttk.Label(top, textvariable=self.status_var, justify="left").grid(
            row=1, column=0, columnspan=9, sticky="w", pady=(8, 0)
        )

        body = ttk.Frame(self, padding=(10, 0, 10, 10))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)

        self.notebook = ttk.Notebook(body)
        self.notebook.grid(row=0, column=0, sticky="nsew")

        self.parcelas_tab = ttk.Frame(self.notebook, padding=8)
        self.poligonos_tab = ttk.Frame(self.notebook, padding=8)
        self.geometrias_tab = ttk.Frame(self.notebook, padding=8)
        self.clientes_parcela_tab = ttk.Frame(self.notebook, padding=8)
        self.clientes_tab = ttk.Frame(self.notebook, padding=8)
        self.notebook.add(self.parcelas_tab, text="Parcelas")
        self.notebook.add(self.poligonos_tab, text="Poligonos Cultivo")
        self.notebook.add(self.geometrias_tab, text="Geometrías")
        self.notebook.add(self.clientes_parcela_tab, text="clientes_parcela")
        self.notebook.add(self.clientes_tab, text="clientes")

        (
            self.parcelas_insert_text,
            self.parcelas_update_text,
            self.parcelas_delete_text,
        ) = self._build_sql_tab(
            self.parcelas_tab,
            "INSERT (parcelas faltantes por refcat)",
            "UPDATE (parcelas existentes por refcat)",
            "DELETE (refcats en BBDD que no existen en Excel)",
        )

        self.poligonos_tab.columnconfigure(0, weight=1)
        self.poligonos_tab.rowconfigure(1, weight=1)
        controls = ttk.Frame(self.poligonos_tab)
        controls.grid(row=0, column=0, sticky="w", pady=(0, 6))
        self.only_missing_cultivo_var = tk.BooleanVar(value=False)
        self.only_missing_cultivo_check = ttk.Checkbutton(
            controls,
            text="Solo poligonos con cultivoAprovechamiento NULL",
            variable=self.only_missing_cultivo_var,
        )
        self.only_missing_cultivo_check.grid(row=0, column=0, sticky="w")
        self.only_improductivos_insert_var = tk.BooleanVar(value=False)
        self.only_improductivos_insert_check = ttk.Checkbutton(
            controls,
            text="Añadir solo improductivos",
            variable=self.only_improductivos_insert_var,
        )
        self.only_improductivos_insert_check.grid(row=0, column=1, sticky="w", padx=(12, 0))

        split = ttk.Panedwindow(self.poligonos_tab, orient="horizontal")
        split.grid(row=1, column=0, sticky="nsew")

        left = ttk.Frame(split, padding=0)
        right = ttk.Frame(split, padding=0)
        split.add(left, weight=1)
        split.add(right, weight=1)

        (
            self.poligonos_insert_text,
            self.poligonos_update_text,
            self.poligonos_delete_text,
        ) = self._build_sql_tab(
            left,
            "INSERT ge_poligonoscultivo",
            "UPDATE ge_poligonoscultivo",
            "DELETE ge_poligonoscultivo",
        )
        (
            self.parcela_poligono_insert_text,
            self.parcela_poligono_update_text,
            self.parcela_poligono_delete_text,
        ) = self._build_sql_tab(
            right,
            "INSERT parcela_poligono",
            "UPDATE parcela_poligono",
            "DELETE parcela_poligono",
        )
        (
            self.parcela_cliente_insert_text,
            self.parcela_cliente_update_text,
            self.parcela_cliente_delete_text,
            self.poligono_cliente_insert_text,
            self.poligono_cliente_update_text,
            self.poligono_cliente_delete_text,
        ) = self._build_sql_tab_split(
            self.clientes_parcela_tab,
            "INSERT parcela_cliente",
            "UPDATE parcela_cliente",
            "DELETE parcela_cliente",
            "INSERT poligono_cliente",
            "UPDATE poligono_cliente",
            "DELETE poligono_cliente",
        )
        self.geometrias_tab.columnconfigure(0, weight=1)
        self.geometrias_tab.rowconfigure(1, weight=1)
        geometrias_controls = ttk.Frame(self.geometrias_tab)
        geometrias_controls.grid(row=0, column=0, sticky="w", pady=(0, 6))
        self.btn_generar_geometrias = ttk.Button(
            geometrias_controls,
            text="Generar geometrías faltantes",
            command=self._start_consultar_faltantes_geometrias,
        )
        self.btn_generar_geometrias.grid(row=0, column=0, sticky="w")
        self.geometrias_update_text = self._make_panel(
            self.geometrias_tab,
            1,
            "UPDATE ge_parcelas.geometrygood desde Catastro/SHP",
        )
        (
            self.clientes_insert_text,
            self.clientes_update_text,
            self.clientes_delete_text,
        ) = self._build_sql_tab(
            self.clientes_tab,
            "INSERT aw_clientes",
            "UPDATE aw_clientes",
            "DELETE aw_clientes",
        )

    def _build_sql_tab(
        self,
        parent: ttk.Frame,
        title_insert: str,
        title_update: str,
        title_delete: str,
    ) -> tuple[tk.Text, tk.Text, tk.Text]:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)
        parent.rowconfigure(2, weight=1)

        insert_text = self._make_panel(parent, 0, title_insert)
        update_text = self._make_panel(parent, 1, title_update)
        delete_text = self._make_panel(parent, 2, title_delete)
        return insert_text, update_text, delete_text

    def _build_sql_tab_split(
        self,
        parent: ttk.Frame,
        left_title_insert: str,
        left_title_update: str,
        left_title_delete: str,
        right_title_insert: str,
        right_title_update: str,
        right_title_delete: str,
    ) -> tuple[tk.Text, tk.Text, tk.Text, tk.Text, tk.Text, tk.Text]:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, weight=1)

        split = ttk.Panedwindow(parent, orient="horizontal")
        split.grid(row=0, column=0, sticky="nsew")

        left = ttk.Frame(split, padding=0)
        right = ttk.Frame(split, padding=0)
        split.add(left, weight=1)
        split.add(right, weight=1)

        left_insert, left_update, left_delete = self._build_sql_tab(
            left,
            left_title_insert,
            left_title_update,
            left_title_delete,
        )
        right_insert, right_update, right_delete = self._build_sql_tab(
            right,
            right_title_insert,
            right_title_update,
            right_title_delete,
        )
        return left_insert, left_update, left_delete, right_insert, right_update, right_delete

    def _make_panel(self, parent: ttk.Frame, row: int, title: str) -> tk.Text:
        panel = ttk.LabelFrame(parent, text=title, padding=6)
        panel.grid(row=row, column=0, sticky="nsew", pady=(0, 8))
        panel.columnconfigure(0, weight=1)
        panel.rowconfigure(0, weight=1)

        txt = tk.Text(panel, wrap="none", font=("Menlo", 11))
        y_scroll = ttk.Scrollbar(panel, orient="vertical", command=txt.yview)
        x_scroll = ttk.Scrollbar(panel, orient="horizontal", command=txt.xview)
        txt.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        txt.grid(row=0, column=0, sticky="nsew")
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")
        self._sql_panels[txt] = panel
        self._sql_panel_titles[txt] = title
        self._refresh_panel_counter(txt)
        return txt

    def _count_sql_statements(self, content: str) -> int:
        # Cada sentencia generada termina con ';'
        return len([part for part in content.split(";") if part.strip()])

    def _refresh_panel_counter(self, widget: tk.Text) -> None:
        panel = self._sql_panels.get(widget)
        base_title = self._sql_panel_titles.get(widget)
        if panel is None or base_title is None:
            return
        content = widget.get("1.0", tk.END)
        count = self._count_sql_statements(content)
        panel.configure(text=f"{base_title} ({count})")

    def refresh_databases(self) -> None:
        try:
            databases = fetch_available_hidrasmart_databases(self.env)
        except Exception as exc:
            messagebox.showerror("Error de conexion", f"No se pudieron cargar las BBDD:\n{exc}")
            return

        self.db_combo["values"] = databases
        if databases:
            self.db_combo.current(0)

        self._refresh_status(extra=f"BBDD detectadas: {len(databases)}")

    def _refresh_status(self, extra: str = "") -> None:
        lines = [
            f".env: {self.env_file}",
            f"Origen parcelas/subparcelas: {self.origen_datos_var.get()}",
            self.shp_parcelas_status,
            self.shp_poligonos_cultivo_status,
            self.excel_parcelas_status,
            self.excel_cliente_parcela_status,
            self.excel_poligono_cliente_status,
            self.excel_poligonos_cultivo_status,
            self.excel_aw_clientes_status,
        ]
        if extra:
            lines.append(extra)
        self.status_var.set("\n".join(lines))

    def _set_text(self, widget: tk.Text, content: str) -> None:
        widget.delete("1.0", tk.END)
        widget.insert("1.0", content)
        self._refresh_panel_counter(widget)

    def _append_line(self, widget: tk.Text, line: str) -> None:
        if widget.get("1.0", tk.END).strip():
            widget.insert(tk.END, "\n")
        widget.insert(tk.END, line)
        self._refresh_panel_counter(widget)
        widget.see(tk.END)
        self.update_idletasks()

    def _log(self, text: str) -> None:
        print(f"[Excel2BBDD] {text}", flush=True)

    def _set_worker_running(self, running: bool) -> None:
        self._worker_running = running
        self.btn_consultar_faltantes.configure(state="disabled" if running else "normal")
        self.only_missing_cultivo_check.configure(state="disabled" if running else "normal")
        self.only_improductivos_insert_check.configure(state="disabled" if running else "normal")
        self.btn_excel_parcelas.configure(state="disabled" if running else "normal")
        self.btn_excel_clientes.configure(state="disabled" if running else "normal")
        self.btn_generar_geometrias.configure(state="disabled" if running else "normal")
        self.origen_datos_combo.configure(state="disabled" if running else "readonly")

    def _selected_schema(self) -> str | None:
        schema = self.db_combo.get().strip()
        if not schema:
            messagebox.showwarning("Seleccion requerida", "Selecciona una base de datos en el combobox.")
            return None
        return schema

    def _active_parcelas_source(self) -> tuple[str, dict[str, ParcelaRow]]:
        if self.origen_datos_var.get() == "Excel":
            return "Excel", self.excel_parcelas_rows
        return "SHP", self.shp_parcelas_rows

    def _active_poligonos_source(self) -> tuple[str, dict[str, PoligonoCultivoSourceRow]]:
        if self.origen_datos_var.get() == "Excel":
            return "Excel", self.excel_poligonos_cultivo_rows
        return "SHP", self.shp_poligonos_cultivo_rows

    def generate_parcelas_sql(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return

        source_label, all_source_rows = self._active_parcelas_source()
        if not all_source_rows:
            self._set_text(self.parcelas_insert_text, "")
            self._set_text(self.parcelas_update_text, "")
            self._set_text(self.parcelas_delete_text, "")
            self._refresh_status(
                extra=(
                    f"[Parcelas] BBDD: {schema} | sin refcat utilizables en {source_label} "
                    "para generar ge_parcelas."
                )
            )
            return

        try:
            allowed_sectors = allowed_sectors_for_schema(schema)
            source_rows = filter_parcela_rows_by_sectors(all_source_rows, allowed_sectors)
            db_refcats = fetch_db_refcats_by_sectors(self.env, schema, allowed_sectors)
            used_ids = fetch_db_parcela_ids(self.env, schema)
        except Exception as exc:
            messagebox.showerror("Error de consulta", f"No se pudo preparar SQL de parcelas para {schema}:\n{exc}")
            return

        source_refcats = set(source_rows.keys())
        missing_in_db = sorted(source_refcats - db_refcats)
        only_in_db = sorted(db_refcats - source_refcats)
        db_refcats_sorted = sorted(db_refcats)
        assigned_ids = allocate_free_ids(set(used_ids), len(missing_in_db))

        insert_sql = build_insert_parcelas_sql(schema, missing_in_db, source_rows, assigned_ids)
        update_sql = build_update_parcelas_sql(schema, db_refcats_sorted, source_rows, allowed_sectors)
        delete_sql = build_delete_parcelas_sql(schema, only_in_db, allowed_sectors)

        self._set_text(self.parcelas_insert_text, insert_sql)
        self._set_text(self.parcelas_update_text, update_sql)
        self._set_text(self.parcelas_delete_text, delete_sql)

        self._refresh_status(
            extra=(
                f"[Parcelas] BBDD: {schema} | sectores: {sorted(allowed_sectors)} | "
                f"{source_label} filtrado(refcat): {len(source_refcats)} | ge_parcelas(refcat): {len(db_refcats)} | "
                f"INSERT: {len(missing_in_db)} | UPDATE: {update_sql.count('UPDATE ')} | DELETE: {len(only_in_db)}"
            )
        )

    def generate_poligonos_sql(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return

        source_label, all_source_rows = self._active_poligonos_source()
        if not all_source_rows:
            self._set_text(self.poligonos_insert_text, "")
            self._set_text(self.poligonos_update_text, "")
            self._set_text(self.poligonos_delete_text, "")
            self._set_text(self.parcela_poligono_insert_text, "")
            self._set_text(self.parcela_poligono_update_text, "")
            self._set_text(self.parcela_poligono_delete_text, "")
            self._refresh_status(
                extra=(
                    f"[Poligonos] BBDD: {schema} | sin refcat utilizables en "
                    f"{source_label} para generar ge_poligonoscultivo."
                )
            )
            return

        try:
            allowed_sectors = allowed_sectors_for_schema(schema)
            source_rows = filter_poligonos_cultivo_by_sectors(
                all_source_rows, allowed_sectors
            )
            db_refcats = fetch_db_poligono_refcats(self.env, schema, allowed_sectors)
            db_parcela_poligono_map = fetch_db_parcela_poligono_map(
                self.env, schema, allowed_sectors
            )
        except Exception as exc:
            messagebox.showerror(
                "Error de consulta",
                f"No se pudo preparar SQL de ge_poligonoscultivo para {schema}:\n{exc}",
            )
            return

        if not source_rows:
            self._set_text(self.poligonos_insert_text, "")
            self._set_text(self.poligonos_update_text, "")
            self._set_text(self.poligonos_delete_text, build_delete_poligonos_sql(schema, sorted(db_refcats)))
            self._set_text(self.parcela_poligono_insert_text, "")
            self._set_text(self.parcela_poligono_update_text, "")
            self._set_text(self.parcela_poligono_delete_text, "")
            self._refresh_status(
                extra=(
                    f"[Poligonos] BBDD: {schema} | sectores: {sorted(allowed_sectors)} | "
                    f"sin refcat de {source_label} para esos sectores."
                )
            )
            return

        source_refcats = set(source_rows.keys())
        missing_in_db = sorted(source_refcats - db_refcats)
        only_in_db = sorted(db_refcats - source_refcats)
        common_refcats = sorted(db_refcats & source_refcats)

        cultivo_ok, cultivo_errors = enrich_poligonos_cultivo_from_catastro(
            source_rows, missing_in_db, log_callback=self._log
        )
        original_missing_in_db = missing_in_db
        only_improductivos = bool(self.only_improductivos_insert_var.get())
        if only_improductivos:
            missing_in_db = [
                refcat
                for refcat in missing_in_db
                if is_cultivo_improductivo(source_rows[refcat].cultivo_aprovechamiento)
            ]
        insert_sql = build_insert_poligonos_sql(schema, missing_in_db, source_rows)
        update_sql = build_update_poligonos_sql(schema, common_refcats, source_rows)
        delete_sql = build_delete_poligonos_sql(schema, only_in_db)

        self._set_text(self.poligonos_insert_text, insert_sql)
        self._set_text(self.poligonos_update_text, update_sql)
        self._set_text(self.poligonos_delete_text, delete_sql)

        source_parcela_poligono = {
            refcat_poligono: row.parent_refcat for refcat_poligono, row in source_rows.items()
        }
        if only_improductivos:
            source_parcela_poligono = {
                refcat_poligono: parent_refcat
                for refcat_poligono, parent_refcat in source_parcela_poligono.items()
                if is_cultivo_improductivo(source_rows[refcat_poligono].cultivo_aprovechamiento)
            }
        source_pp_keys = set(source_parcela_poligono.keys())
        db_pp_keys = set(db_parcela_poligono_map.keys())
        missing_pp = sorted(source_pp_keys - db_pp_keys)
        only_db_pp = sorted(db_pp_keys - source_pp_keys)
        common_pp = sorted(source_pp_keys & db_pp_keys)

        insert_pp_sql = build_insert_parcela_poligono_sql(schema, missing_pp, source_parcela_poligono)
        update_pp_sql = build_update_parcela_poligono_sql(schema, common_pp, source_parcela_poligono)
        delete_pp_sql = build_delete_parcela_poligono_sql(schema, only_db_pp)

        self._set_text(self.parcela_poligono_insert_text, insert_pp_sql)
        self._set_text(self.parcela_poligono_update_text, update_pp_sql)
        self._set_text(self.parcela_poligono_delete_text, delete_pp_sql)

        self._refresh_status(
            extra=(
                f"[Poligonos] BBDD: {schema} | sectores: {sorted(allowed_sectors)} | "
                f"{source_label}(refcat): {len(source_refcats)} | "
                f"ge_poligonoscultivo(refcatPoligono): {len(db_refcats)} | "
                f"INSERT: {self._count_sql_statements(insert_sql)} | "
                f"filtro improductivos INSERT: {'sí' if only_improductivos else 'no'} "
                f"({len(missing_in_db)}/{len(original_missing_in_db)}) | "
                f"cultivo Catastro INSERT: {cultivo_ok}/{len(original_missing_in_db)} (sin match/error: {cultivo_errors}) | "
                f"UPDATE: {self._count_sql_statements(update_sql)} | "
                f"DELETE: {self._count_sql_statements(delete_sql)} | "
                f"parcela_poligono -> INSERT: {len(missing_pp)} UPDATE: {len(common_pp)} DELETE: {len(only_db_pp)}"
            )
        )

    def generate_all_sql(self) -> None:
        self.generate_parcelas_sql()
        self.generate_poligonos_sql()
        self.generate_clientes_parcela_sql()
        self.generate_clientes_sql()
        self._start_consultar_faltantes_geometrias()

    def generate_clientes_parcela_sql(self) -> None:
        schema = self._selected_schema()
        if not schema:
            return

        if not self.excel_cliente_parcela_map and not self.excel_poligono_cliente_map:
            self._set_text(self.parcela_cliente_insert_text, "")
            self._set_text(self.parcela_cliente_update_text, "")
            self._set_text(self.parcela_cliente_delete_text, "")
            self._set_text(self.poligono_cliente_insert_text, "")
            self._set_text(self.poligono_cliente_update_text, "")
            self._set_text(self.poligono_cliente_delete_text, "")
            self._refresh_status(
                extra=(
                    f"[clientes_parcela] BBDD: {schema} | sin relaciones utilizables en Excel para generar "
                    "parcela_cliente ni poligono_cliente."
                )
            )
            return

        try:
            db_parcelas = fetch_db_parcela_key_to_refcats(self.env, schema)
            aw_schema, aw_client_ids = fetch_aw_clientes_ids(self.env)
            db_relations = fetch_db_parcela_cliente_map(self.env, schema)
            db_relations_poligono = fetch_db_poligono_cliente_map(self.env, schema)
        except Exception as exc:
            messagebox.showerror(
                "Error de consulta",
                f"No se pudo preparar SQL de parcela_cliente/poligono_cliente para {schema}:\n{exc}",
            )
            return

        status_lines: list[str] = []

        if self.excel_cliente_parcela_map or self.excel_poligono_cliente_map:
            source_relations: dict[tuple[str, int], int | None] = {}
            parcelas_sin_match = 0
            parcelas_ambiguas = 0
            subparcelas_sin_match_parcela = 0
            subparcelas_ambiguas_parcela = 0
            relaciones_aportadas_por_subparcelas = 0
            clientes_no_encontrados: set[int] = set()

            for parcela_key, client_ids in self.excel_cliente_parcela_map.items():
                refcats = db_parcelas.get(parcela_key)
                if not refcats:
                    parcelas_sin_match += 1
                    continue
                if len(refcats) != 1:
                    parcelas_ambiguas += 1
                    continue
                refcat = next(iter(refcats))
                for id_cliente in client_ids:
                    if id_cliente not in aw_client_ids:
                        clientes_no_encontrados.add(id_cliente)
                        continue
                    source_relations[(refcat, id_cliente)] = None

            for poligono_key, client_ids in self.excel_poligono_cliente_map.items():
                refcats = db_parcelas.get((poligono_key[0], poligono_key[1]))
                if not refcats:
                    subparcelas_sin_match_parcela += 1
                    continue
                if len(refcats) != 1:
                    subparcelas_ambiguas_parcela += 1
                    continue
                refcat = next(iter(refcats))
                for id_cliente in client_ids:
                    if id_cliente not in aw_client_ids:
                        clientes_no_encontrados.add(id_cliente)
                        continue
                    relation_key = (refcat, id_cliente)
                    if relation_key not in source_relations:
                        relaciones_aportadas_por_subparcelas += 1
                    source_relations[relation_key] = None

            source_keys = set(source_relations.keys())
            db_keys = set(db_relations.keys())
            missing_in_db = sorted(source_keys - db_keys)
            only_in_db = sorted(db_keys - source_keys)
            source_keys_sorted = sorted(source_keys)

            insert_sql = build_insert_parcela_cliente_sql(schema, aw_schema, missing_in_db, source_relations)
            update_sql = build_update_parcela_cliente_sql(schema, source_keys_sorted, source_relations)
            delete_sql = build_delete_parcela_cliente_sql(schema, only_in_db)

            self._set_text(self.parcela_cliente_insert_text, insert_sql)
            self._set_text(self.parcela_cliente_update_text, update_sql)
            self._set_text(self.parcela_cliente_delete_text, delete_sql)

            status_lines.append(
                f"[clientes_parcela] BBDD: {schema} | aw_clientes: {aw_schema} ({len(aw_client_ids)} ids) | "
                f"origen Excel(refCat,idCliente): {len(source_keys)} | BBDD actual: {len(db_keys)} | "
                f"INSERT: {len(missing_in_db)} | UPDATE: {len(source_keys_sorted)} | DELETE: {len(only_in_db)} | "
                f"parcelas sin ge_parcelas: {parcelas_sin_match} | parcelas ambiguas: {parcelas_ambiguas} | "
                f"relaciones añadidas desde subparcelas: {relaciones_aportadas_por_subparcelas} | "
                f"subparcelas sin ge_parcelas: {subparcelas_sin_match_parcela} | "
                f"subparcelas ambiguas: {subparcelas_ambiguas_parcela} | "
                f"idCliente inexistente en aw_clientes: {len(clientes_no_encontrados)}"
            )
        else:
            self._set_text(self.parcela_cliente_insert_text, "")
            self._set_text(self.parcela_cliente_update_text, "")
            self._set_text(self.parcela_cliente_delete_text, "")
            status_lines.append(
                f"[clientes_parcela] BBDD: {schema} | sin relaciones utilizables en Excel para generar parcela_cliente."
            )

        if self.excel_poligono_cliente_map:
            source_relations_poligono: dict[tuple[str, int], int | None] = {}
            subparcelas_sin_match = 0
            subparcelas_ambiguas = 0
            clientes_no_encontrados_poligono: set[int] = set()

            for poligono_key, client_ids in self.excel_poligono_cliente_map.items():
                refcats_parcela = db_parcelas.get((poligono_key[0], poligono_key[1]))
                if not refcats_parcela:
                    subparcelas_sin_match += 1
                    continue
                if len(refcats_parcela) != 1:
                    subparcelas_ambiguas += 1
                    continue
                refcat_parcela = next(iter(refcats_parcela))
                refcat_poligono = build_refcat_poligono(refcat_parcela, poligono_key[2])
                for id_cliente in client_ids:
                    if id_cliente not in aw_client_ids:
                        clientes_no_encontrados_poligono.add(id_cliente)
                        continue
                    source_relations_poligono[(refcat_poligono, id_cliente)] = None

            source_keys_poligono = set(source_relations_poligono.keys())
            db_keys_poligono = set(db_relations_poligono.keys())
            missing_in_db_poligono = sorted(source_keys_poligono - db_keys_poligono)
            only_in_db_poligono = sorted(db_keys_poligono - source_keys_poligono)
            source_keys_poligono_sorted = sorted(source_keys_poligono)

            insert_sql_poligono = build_insert_poligono_cliente_sql(
                schema, aw_schema, missing_in_db_poligono, source_relations_poligono
            )
            update_sql_poligono = build_update_poligono_cliente_sql(
                schema, source_keys_poligono_sorted, source_relations_poligono
            )
            delete_sql_poligono = build_delete_poligono_cliente_sql(schema, only_in_db_poligono)

            self._set_text(self.poligono_cliente_insert_text, insert_sql_poligono)
            self._set_text(self.poligono_cliente_update_text, update_sql_poligono)
            self._set_text(self.poligono_cliente_delete_text, delete_sql_poligono)

            status_lines.append(
                f"[poligono_cliente] origen Excel(refcatPoligono,idCliente): {len(source_keys_poligono)} | "
                f"BBDD actual: {len(db_keys_poligono)} | INSERT: {len(missing_in_db_poligono)} | "
                f"UPDATE: {len(source_keys_poligono_sorted)} | DELETE: {len(only_in_db_poligono)} | "
                f"subparcelas sin ge_parcelas: {subparcelas_sin_match} | "
                f"parcelas ambiguas: {subparcelas_ambiguas} | "
                f"idCliente inexistente en aw_clientes: {len(clientes_no_encontrados_poligono)}"
            )
        else:
            self._set_text(self.poligono_cliente_insert_text, "")
            self._set_text(self.poligono_cliente_update_text, "")
            self._set_text(self.poligono_cliente_delete_text, "")
            status_lines.append(
                f"[poligono_cliente] BBDD: {schema} | sin relaciones utilizables en Excel para generar poligono_cliente."
            )

        self._refresh_status(extra="\n".join(status_lines))

    def generate_clientes_sql(self) -> None:
        if not self.excel_aw_clientes_map:
            self._set_text(self.clientes_insert_text, "")
            self._set_text(self.clientes_update_text, "")
            self._set_text(self.clientes_delete_text, "")
            self._refresh_status(
                extra="[clientes] Sin Excel utilizable para sincronizar aw_clientes."
            )
            return

        try:
            aw_schema, db_rows = fetch_aw_clientes_rows(self.env)
        except Exception as exc:
            messagebox.showerror("Error de consulta", f"No se pudo preparar SQL de aw_clientes:\n{exc}")
            return

        source_ids = set(self.excel_aw_clientes_map.keys())
        db_ids = set(db_rows.keys())

        missing_in_db = sorted(source_ids - db_ids)
        common_ids = sorted(source_ids & db_ids)
        only_in_db = sorted(db_ids - source_ids)

        insert_sql = build_insert_aw_clientes_sql(aw_schema, missing_in_db, self.excel_aw_clientes_map)
        update_sql = build_update_aw_clientes_sql(aw_schema, common_ids, self.excel_aw_clientes_map)
        delete_sql = build_delete_aw_clientes_sql(aw_schema, only_in_db)

        self._set_text(self.clientes_insert_text, insert_sql)
        self._set_text(self.clientes_update_text, update_sql)
        self._set_text(self.clientes_delete_text, delete_sql)

        self._refresh_status(
            extra=(
                f"[clientes] aw_clientes: {aw_schema} | Excel: {len(source_ids)} | BBDD: {len(db_ids)} | "
                f"INSERT: {len(missing_in_db)} | UPDATE: {len(common_ids)} | DELETE: {len(only_in_db)}"
            )
        )

    def consultar_faltantes_paraje(self) -> None:
        if self._worker_running:
            return

        selected_tab = self.nametowidget(self.notebook.select())
        if selected_tab == self.poligonos_tab:
            self._start_consultar_faltantes_cultivo_poligonos()
            return
        if selected_tab == self.geometrias_tab:
            self._start_consultar_faltantes_geometrias()
            return
        if selected_tab == self.clientes_parcela_tab or selected_tab == self.clientes_tab:
            messagebox.showinfo(
                "Accion no disponible",
                "Las vistas clientes_parcela y clientes no usan 'Consultar faltantes'. Usa 'Generar SQL Todo'.",
            )
            return

        schema = self._selected_schema()
        if not schema:
            return
        self._set_text(self.parcelas_update_text, "")
        self._set_worker_running(True)
        self._refresh_status(extra=f"[Faltantes paraje] Ejecutando consulta en segundo plano para {schema}...")
        threading.Thread(
            target=self._worker_consultar_faltantes_paraje,
            args=(schema,),
            daemon=True,
        ).start()

    def _worker_consultar_faltantes_paraje(self, schema: str) -> None:
        try:
            refcats = fetch_db_refcats_without_paraje(self.env, schema)
        except Exception as exc:
            self.after(
                0,
                lambda e=exc: (
                    self._set_worker_running(False),
                    messagebox.showerror(
                        "Error de consulta",
                        f"No se pudieron consultar parcelas sin paraje en {schema}:\n{e}",
                    ),
                ),
            )
            return

        if not refcats:
            self.after(
                0,
                lambda: (
                    self._set_worker_running(False),
                    self._refresh_status(
                        extra=f"[Faltantes paraje] BBDD: {schema} | no hay parcelas con paraje NULL."
                    ),
                ),
            )
            return

        ok = 0
        errors = 0
        started = time.time()

        for refcat in refcats:
            paraje, _error = fetch_paraje_from_catastro(refcat)
            if paraje:
                line = (
                    f"UPDATE {schema}.ge_parcelas "
                    f"SET paraje = {sql_string(paraje)} "
                    f"WHERE refCat = {sql_string(refcat)};"
                )
                ok += 1
                self.after(0, lambda l=line: self._append_line(self.parcelas_update_text, l))
            else:
                errors += 1

        elapsed = time.time() - started
        self.after(
            0,
            lambda: (
                self._set_worker_running(False),
                self._refresh_status(
                    extra=(
                        f"[Faltantes paraje] BBDD: {schema} | revisadas: {len(refcats)} | "
                        f"UPDATE: {ok} | errores: {errors} | tiempo: {elapsed:.1f}s"
                    )
                ),
            ),
        )

    def _start_consultar_faltantes_geometrias(self) -> None:
        if self._worker_running:
            return

        schema = self._selected_schema()
        if not schema:
            return
        self._set_text(self.geometrias_update_text, "")
        self._set_worker_running(True)
        self._refresh_status(
            extra=f"[Geometrías] Consultando geometrías faltantes en Catastro/SHP para {schema}..."
        )
        threading.Thread(
            target=self._worker_consultar_faltantes_geometrias,
            args=(schema,),
            daemon=True,
        ).start()

    def _worker_consultar_faltantes_geometrias(self, schema: str) -> None:
        try:
            refcats = fetch_db_refcats_without_geometry(self.env, schema)
            self._log(
                f"Consultar geometrías iniciado. schema={schema}, refcats={len(refcats)}"
            )
        except Exception as exc:
            self._log(f"ERROR consultando refCat sin geometrygood: {exc}")
            self._log(traceback.format_exc())
            self.after(
                0,
                lambda e=exc: (
                    self._set_worker_running(False),
                    messagebox.showerror(
                        "Error de consulta",
                        f"No se pudieron consultar parcelas sin geometrygood en {schema}:\n{e}",
                    ),
                ),
            )
            return

        if not refcats:
            self.after(
                0,
                lambda: (
                    self._set_worker_running(False),
                    self._refresh_status(
                        extra=f"[Geometrías] BBDD: {schema} | no hay parcelas con geometrygood NULL."
                    ),
                ),
            )
            return

        ok = 0
        ok_catastro = 0
        ok_shp = 0
        errors = 0
        started = time.time()
        zoning_cache: dict[str, tuple[dict[str, CatastroParcelGeometry], str | None]] = {}
        shp_cache: dict[str, CatastroParcelGeometry] | None = None
        shp_error: str | None = None

        for index, refcat in enumerate(refcats, start=1):
            refcat = normalize_refcat(refcat)
            cod_zona = refcat[:9]
            if len(cod_zona) < 9:
                errors += 1
                self._log(f"[{index}/{len(refcats)}] REFCAT inválido para zona: {refcat}")
                continue

            cached = zoning_cache.get(cod_zona)
            if cached is None:
                geometries, error = fetch_parcel_geometries_from_catastro_zoning(cod_zona)
                zoning_cache[cod_zona] = (geometries, error)
                if error and not geometries:
                    self._log(f"[{index}/{len(refcats)}] ERROR Catastro zona={cod_zona}: {error}")
            else:
                geometries, error = cached

            parcel_geometry = geometries.get(refcat)
            source = "Catastro"
            if not parcel_geometry:
                sample_keys = ", ".join(list(geometries.keys())[:5]) if geometries else "<sin claves>"
                self._log(
                    f"[{index}/{len(refcats)}] SIN GEOMETRÍA ref={refcat} zona={cod_zona}. "
                    f"Claves disponibles muestra: {sample_keys}. Probando fallback SHP."
                )
                if shp_cache is None and shp_error is None:
                    shp_cache, shp_error = load_parcel_geometries_from_shp(self.base_dir)
                    if shp_error:
                        self._log(f"Fallback SHP no disponible: {shp_error}")
                    else:
                        self._log(f"Fallback SHP cargado: {len(shp_cache)} geometrías.")
                if shp_cache is not None:
                    parcel_geometry = shp_cache.get(refcat)
                    source = "SHP"

            if not parcel_geometry:
                errors += 1
                self._log(f"[{index}/{len(refcats)}] SIN GEOMETRÍA ref={refcat} en Catastro ni SHP.")
                continue

            line = build_update_parcela_geometry_sql(
                schema,
                refcat,
                parcel_geometry.geometry_wkt,
                parcel_geometry.fecha_alta,
            )
            self.after(0, lambda l=line: self._append_line(self.geometrias_update_text, l))
            ok += 1
            if source == "SHP":
                ok_shp += 1
            else:
                ok_catastro += 1
            fecha_info = f", fechaAlta={parcel_geometry.fecha_alta}" if parcel_geometry.fecha_alta else ""
            self._log(
                f"[{index}/{len(refcats)}] UPDATE geometrygood{fecha_info} generado para {refcat} desde {source}"
            )

        elapsed = time.time() - started
        self._log(
            f"Consultar geometrías finalizado. schema={schema}, revisadas={len(refcats)}, "
            f"updates={ok}, catastro={ok_catastro}, shp={ok_shp}, errores={errors}, "
            f"zonas={len(zoning_cache)}, tiempo={elapsed:.1f}s"
        )
        self.after(
            0,
            lambda: (
                self._set_worker_running(False),
                self._refresh_status(
                    extra=(
                        f"[Geometrías] BBDD: {schema} | revisadas: {len(refcats)} | "
                        f"UPDATE: {ok} (Catastro: {ok_catastro}, SHP: {ok_shp}) | "
                        f"errores/sin match: {errors} | "
                        f"zonas consultadas: {len(zoning_cache)} | tiempo: {elapsed:.1f}s"
                    )
                ),
            ),
        )

    def _start_consultar_faltantes_cultivo_poligonos(self) -> None:
        if self._worker_running:
            return

        schema = self._selected_schema()
        if not schema:
            return
        only_missing = bool(self.only_missing_cultivo_var.get())
        self._set_text(self.poligonos_update_text, "")
        self._set_worker_running(True)
        mode = "solo NULL" if only_missing else "todos los poligonos"
        self._refresh_status(
            extra=f"[Faltantes cultivo] Ejecutando consulta en segundo plano para {schema} ({mode})..."
        )
        threading.Thread(
            target=self._worker_consultar_faltantes_cultivo_poligonos,
            args=(schema, only_missing),
            daemon=True,
        ).start()

    def _worker_consultar_faltantes_cultivo_poligonos(self, schema: str, only_missing: bool) -> None:
        try:
            sql_mode = (
                "WHERE cultivoAprovechamiento IS NULL OR TRIM(cultivoAprovechamiento)=''"
                if only_missing
                else "todos los registros"
            )
            self._log(
                f"Consultar faltantes cultivo iniciado. schema={schema}, modo={'solo NULL' if only_missing else 'todos'} ({sql_mode})"
            )
            refcats_poligono = fetch_db_refcat_poligono_for_cultivo(
                self.env, schema, only_missing=only_missing
            )
            self._log(f"Registros objetivo recuperados: {len(refcats_poligono)}")
        except Exception as exc:
            self._log(f"ERROR consultando refcatPoligono objetivo: {exc}")
            self._log(traceback.format_exc())
            self.after(
                0,
                lambda e=exc: (
                    self._set_worker_running(False),
                    messagebox.showerror(
                        "Error de consulta",
                        f"No se pudieron consultar poligonos sin cultivoAprovechamiento en {schema}:\n{e}",
                    ),
                ),
            )
            return

        if not refcats_poligono:
            self.after(
                0,
                lambda: (
                    self._set_worker_running(False),
                    self._refresh_status(
                        extra=(
                            f"[Faltantes cultivo] BBDD: {schema} | sin registros para el modo "
                            f"{'solo NULL' if only_missing else 'todos'}."
                        )
                    ),
                ),
            )
            return

        ok = 0
        errors = 0
        started = time.time()
        parent_cache: dict[str, dict[str, str]] = {}

        for index, refcat_poligono in enumerate(refcats_poligono, start=1):
            parent_refcat = normalize_refcat(refcat_poligono)[:14]
            cultivo_map = parent_cache.get(parent_refcat)
            if cultivo_map is None:
                cultivo_map, error = fetch_cultivo_map_from_catastro(parent_refcat)
                parent_cache[parent_refcat] = cultivo_map
                if error and not cultivo_map:
                    self._log(
                        f"[{index}/{len(refcats_poligono)}] ERROR Catastro parent={parent_refcat} ref={refcat_poligono}: {error}"
                    )
                    errors += 1
                    continue
            cultivo = cultivo_map.get(normalize_refcat(refcat_poligono))
            if not cultivo:
                sample_keys = ", ".join(list(cultivo_map.keys())[:5]) if cultivo_map else "<sin claves>"
                self._log(
                    f"[{index}/{len(refcats_poligono)}] SIN MATCH ref={refcat_poligono} parent={parent_refcat}. "
                    f"Claves disponibles muestra: {sample_keys}"
                )
                errors += 1
                continue

            line = (
                f"UPDATE IGNORE {schema}.ge_poligonoscultivo "
                f"SET cultivoAprovechamiento = {sql_string(cultivo)} "
                f"WHERE refcatPoligono = {sql_string(refcat_poligono)};"
            )
            self._log(f"[{index}/{len(refcats_poligono)}] UPDATE generado para {refcat_poligono}")
            self.after(0, lambda l=line: self._append_line(self.poligonos_update_text, l))
            ok += 1

        elapsed = time.time() - started
        self._log(
            f"Consultar faltantes cultivo finalizado. schema={schema}, modo={'solo NULL' if only_missing else 'todos'}, "
            f"revisadas={len(refcats_poligono)}, updates={ok}, errores={errors}, tiempo={elapsed:.1f}s"
        )
        self.after(
            0,
            lambda: (
                self._set_worker_running(False),
                self._refresh_status(
                    extra=(
                        f"[Faltantes cultivo] BBDD: {schema} ({'solo NULL' if only_missing else 'todos'}) | "
                        f"revisadas: {len(refcats_poligono)} | "
                        f"UPDATE: {ok} | errores: {errors} | tiempo: {elapsed:.1f}s"
                    )
                ),
            ),
        )


def main() -> None:
    app = ParcelasSyncApp()
    app.mainloop()


if __name__ == "__main__":
    main()
