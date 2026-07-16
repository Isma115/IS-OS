#!/usr/bin/env python3
from __future__ import annotations

import csv
import hashlib
import json
import math
import queue
import ssl
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import webbrowser
import xml.etree.ElementTree as ET
from dataclasses import dataclass, fields
from pathlib import Path
from typing import Callable, Iterable

try:
    import folium
    from pyproj import Transformer
except ImportError as exc:  # pragma: no cover - visible at runtime
    print(
        "Faltan dependencias. Instala folium y pyproj. "
        f"Detalle: {exc}",
        file=sys.stderr,
    )
    raise

import tkinter as tk
from tkinter import messagebox, ttk


APP_NAME = "Visor API Catastro sin SHP"
DEFAULT_MUNICIPIO = "Argamasilla de Alba (Ciudad Real)"

# No se usa ningun SHP. Esta configuracion solo define el municipio y una caja
# aproximada en ETRS89 / UTM 30N para pedir las zonas al WFS por teselas.
MUNICIPIOS = {
    DEFAULT_MUNICIPIO: {
        "delegacion": "13",
        "municipio": "019",
        "sector_rustico": "A",
        "zoning_prefix": "13019A",
        "bbox_25830": (482000.0, 4311500.0, 509700.0, 4339500.0),
        "center_25830": (495800.0, 4332300.0),
    },
}

WFS_CP_URL = "https://ovc.catastro.meh.es/INSPIRE/wfsCP.aspx"
WMS_CARTO_URL = "https://ovc.catastro.meh.es/Cartografia/WMS/ServidorWMS.aspx"
DNPRC_URL = (
    "https://ovc.catastro.meh.es/OVCServWeb/OVCWcfCallejero/"
    "COVCCallejero.svc/rest/Consulta_DNPRC"
)
SRS_UTM30 = "EPSG::25830"
TILE_SIZE_M = 5000.0  # limite oficial para CP:CadastralZoning: 25 km2
CSV_COLUMNS = [
    "municipio",
    "cod_zona",
    "poligono",
    "refcat",
    "parcela",
    "subparcela",
    "paraje",
    "cultivo_codigo",
    "cultivo",
    "intensidad_productiva",
    "superficie_subparcela_m2",
    "area_parcela_m2",
    "fuente",
    "error",
]


@dataclass(frozen=True)
class GeometryFeature:
    local_id: str
    label: str
    geometry: dict[str, object]
    bbox: tuple[float, float, float, float]
    center: tuple[float, float]
    area_m2: float
    properties: dict[str, str]


@dataclass(frozen=True)
class SubparcelaRecord:
    municipio: str
    cod_zona: str
    poligono: str
    refcat: str
    parcela: str
    subparcela: str
    paraje: str
    cultivo_codigo: str
    cultivo: str
    intensidad_productiva: str
    superficie_subparcela_m2: str
    area_parcela_m2: str
    fuente: str
    error: str = ""

    def as_dict(self) -> dict[str, str]:
        return {field.name: str(getattr(self, field.name) or "") for field in fields(self)}


TRANSFORMER_TO_WGS84 = Transformer.from_crs("EPSG:25830", "EPSG:4326", always_xy=True)


def clean_text(value: object) -> str:
    return " ".join(str(value or "").strip().split())


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def children(element: ET.Element | None, name: str) -> list[ET.Element]:
    if element is None:
        return []
    return [child for child in list(element) if local_name(child.tag) == name]


def first_child(element: ET.Element | None, name: str) -> ET.Element | None:
    found = children(element, name)
    return found[0] if found else None


def find_first_descendant(element: ET.Element | None, name: str) -> ET.Element | None:
    if element is None:
        return None
    for candidate in element.iter():
        if local_name(candidate.tag) == name:
            return candidate
    return None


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


def descendant_text(element: ET.Element | None, name: str) -> str:
    found = find_first_descendant(element, name)
    return clean_text(found.text if found is not None else "")


def normalize_refcat(value: object) -> str:
    return "".join(ch for ch in clean_text(value).upper() if ch.isalnum())


def only_digits(value: object) -> str:
    return "".join(ch for ch in clean_text(value) if ch.isdigit())


def normalize_poligono(value: object) -> str:
    digits = only_digits(value)
    return digits.zfill(3) if digits else clean_text(value).zfill(3)


def normalize_parcela(value: object) -> str:
    digits = only_digits(value)
    return digits.zfill(5) if digits else clean_text(value).zfill(5)


def format_subparcela(value: object) -> str:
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


def refcat_to_poligono_parcela(refcat: str) -> tuple[str, str]:
    refcat = normalize_refcat(refcat)
    if len(refcat) >= 14 and refcat[5:6].isalpha():
        poligono = refcat[6:9]
        parcela = refcat[9:14]
        if poligono.isdigit() and parcela.isdigit():
            return poligono.zfill(3), parcela.zfill(5)
    return "", ""


def build_ssl_context() -> ssl.SSLContext:
    try:
        import certifi
    except ImportError:
        return ssl.create_default_context()
    return ssl.create_default_context(cafile=certifi.where())


def url_with_params(base_url: str, params: dict[str, object]) -> str:
    return f"{base_url}?{urllib.parse.urlencode(params)}"


def cache_path_for_url(cache_dir: Path, url: str) -> Path:
    digest = hashlib.sha1(url.encode("utf-8")).hexdigest()
    return cache_dir / f"{digest}.xml"


def fetch_url_text(
    url: str,
    cache_dir: Path,
    timeout: float,
    retries: int,
    delay: float,
    force: bool,
    ssl_context: ssl.SSLContext,
) -> tuple[str, str]:
    cache_dir.mkdir(parents=True, exist_ok=True)
    cache_path = cache_path_for_url(cache_dir, url)
    if cache_path.exists() and not force:
        return cache_path.read_text(encoding="utf-8", errors="ignore"), ""

    last_error = ""
    request = urllib.request.Request(url, headers={"User-Agent": "HidraSmart-Catastro-API/2.0"})
    for attempt in range(1, retries + 1):
        try:
            with urllib.request.urlopen(request, timeout=timeout, context=ssl_context) as response:
                body = response.read()
            text = body.decode("utf-8", errors="replace")
            if "�" in text[:500]:
                text = body.decode("ISO-8859-1", errors="replace")
            cache_path.write_text(text, encoding="utf-8")
            if delay > 0:
                time.sleep(delay)
            return text, ""
        except (TimeoutError, OSError, urllib.error.URLError) as exc:
            last_error = str(exc)
            if attempt < retries:
                time.sleep(max(delay, 0.5) * attempt)
    return "", last_error or "error de conexion"


def wfs_bbox_url(xmin: float, ymin: float, xmax: float, ymax: float) -> str:
    return url_with_params(
        WFS_CP_URL,
        {
            "service": "wfs",
            "version": "2.0.0",
            "request": "getfeature",
            "Typenames": "cp.cadastralzoning",
            "SRSname": SRS_UTM30,
            "bbox": f"{xmin:.2f},{ymin:.2f},{xmax:.2f},{ymax:.2f}",
        },
    )


def wfs_parcels_by_zoning_url(cod_zona: str) -> str:
    return url_with_params(
        WFS_CP_URL,
        {
            "service": "wfs",
            "version": "2",
            "request": "getfeature",
            "STOREDQUERIE_ID": "GetParcelsByZoning",
            "cod_zona": cod_zona,
            "srsname": SRS_UTM30,
        },
    )


def dnprc_url(refcat: str) -> str:
    return url_with_params(DNPRC_URL, {"RefCat": normalize_refcat(refcat)})


def iter_tiles(bbox: tuple[float, float, float, float], tile_size: float = TILE_SIZE_M) -> Iterable[tuple[float, float, float, float]]:
    xmin, ymin, xmax, ymax = bbox
    x = xmin
    while x < xmax:
        y = ymin
        while y < ymax:
            yield x, y, min(x + tile_size, xmax), min(y + tile_size, ymax)
            y += tile_size
        x += tile_size


def bbox_from_center(center: tuple[float, float], radius_km: float) -> tuple[float, float, float, float]:
    x, y = center
    radius_m = max(radius_km, 0.1) * 1000.0
    return x - radius_m, y - radius_m, x + radius_m, y + radius_m


def parse_float_list(value: str) -> list[float]:
    return [float(part) for part in clean_text(value).split() if part]


def ring_area_xy(ring: list[tuple[float, float]]) -> float:
    if len(ring) < 3:
        return 0.0
    area = 0.0
    for index, (x1, y1) in enumerate(ring):
        x2, y2 = ring[(index + 1) % len(ring)]
        area += x1 * y2 - x2 * y1
    return area / 2.0


def transform_ring_to_geojson(ring: list[tuple[float, float]]) -> list[list[float]]:
    coordinates: list[list[float]] = []
    for x, y in ring:
        lon, lat = TRANSFORMER_TO_WGS84.transform(x, y)
        coordinates.append([round(lon, 8), round(lat, 8)])
    return coordinates


def read_ring(ring_element: ET.Element | None) -> list[tuple[float, float]]:
    pos_list = find_first_descendant(ring_element, "posList")
    if pos_list is None or not pos_list.text:
        return []
    numbers = parse_float_list(pos_list.text)
    if len(numbers) < 4:
        return []
    return list(zip(numbers[0::2], numbers[1::2], strict=False))


def geometry_from_feature(feature: ET.Element) -> tuple[dict[str, object], tuple[float, float, float, float], tuple[float, float], float]:
    polygons: list[list[list[list[float]]]] = []
    raw_points: list[tuple[float, float]] = []
    total_area = 0.0

    for patch in [element for element in feature.iter() if local_name(element.tag) == "PolygonPatch"]:
        exterior = find_path(patch, "exterior", "LinearRing")
        exterior_ring = read_ring(exterior)
        if not exterior_ring:
            continue
        raw_points.extend(exterior_ring)
        area = abs(ring_area_xy(exterior_ring))
        rings = [transform_ring_to_geojson(exterior_ring)]
        for interior in children(patch, "interior"):
            interior_ring = read_ring(first_child(interior, "LinearRing"))
            if not interior_ring:
                continue
            raw_points.extend(interior_ring)
            area -= abs(ring_area_xy(interior_ring))
            rings.append(transform_ring_to_geojson(interior_ring))
        total_area += max(area, 0.0)
        polygons.append(rings)

    if not polygons or not raw_points:
        empty = {"type": "Polygon", "coordinates": []}
        return empty, (0.0, 0.0, 0.0, 0.0), (0.0, 0.0), 0.0

    xs = [point[0] for point in raw_points]
    ys = [point[1] for point in raw_points]
    bbox_utm = (min(xs), min(ys), max(xs), max(ys))
    center_utm = ((bbox_utm[0] + bbox_utm[2]) / 2, (bbox_utm[1] + bbox_utm[3]) / 2)
    center_lon, center_lat = TRANSFORMER_TO_WGS84.transform(*center_utm)
    if len(polygons) == 1:
        geometry = {"type": "Polygon", "coordinates": polygons[0]}
    else:
        geometry = {"type": "MultiPolygon", "coordinates": polygons}
    return geometry, bbox_utm, (center_lon, center_lat), total_area


def parse_wfs_exception(xml_text: str) -> str:
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError:
        return ""
    exception_texts = [clean_text(element.text) for element in root.iter() if local_name(element.tag) in {"ExceptionText", "ServiceException"}]
    exception_texts = [text for text in exception_texts if text]
    return "; ".join(exception_texts)


def parse_wfs_features(xml_text: str, feature_name: str) -> tuple[list[GeometryFeature], str]:
    if not xml_text.strip():
        return [], "Respuesta vacia"
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        return [], f"XML WFS no valido: {exc}"

    exception = parse_wfs_exception(xml_text)
    if exception:
        return [], exception

    features: list[GeometryFeature] = []
    for element in root.iter():
        if local_name(element.tag) != feature_name:
            continue
        geometry, bbox, center, computed_area = geometry_from_feature(element)
        local_id = descendant_text(element, "localId")
        label = text_path(element, "label") or local_id[-3:]
        area_value = text_path(element, "areaValue")
        refcat = text_path(element, "nationalCadastralReference") or local_id
        zoning_ref = descendant_text(element, "nationalCadastalZoningReference") or local_id
        begin_lifespan = text_path(element, "beginLifespanVersion")
        area_m2 = float(area_value) if area_value else computed_area
        properties = {
            "local_id": local_id,
            "label": label,
            "refcat": normalize_refcat(refcat),
            "cod_zona": zoning_ref,
            "area_m2": f"{area_m2:.0f}" if area_m2 else "",
            "begin_lifespan": begin_lifespan,
        }
        features.append(
            GeometryFeature(
                local_id=local_id,
                label=label,
                geometry=geometry,
                bbox=bbox,
                center=center,
                area_m2=area_m2,
                properties=properties,
            )
        )
    return features, ""


def parse_dnprc_subparcelas(xml_text: str, refcat: str) -> tuple[list[dict[str, str]], str]:
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError as exc:
        return [], f"XML no valido: {exc}"

    errors = [clean_text(text_path(err, "des")) for err in root.iter() if local_name(err.tag) == "err"]
    errors = [error for error in errors if error]
    if errors:
        return [], "; ".join(errors)

    rows: list[dict[str, str]] = []
    for bico in [element for element in root.iter() if local_name(element.tag) == "bico"]:
        bi = first_child(bico, "bi")
        dt = first_child(bi, "dt")
        lorus = find_lorus(dt)
        cpp = first_child(lorus, "cpp")
        poligono = normalize_poligono(text_path(cpp, "cpo"))
        parcela = normalize_parcela(text_path(cpp, "cpa"))
        if not only_digits(poligono) or not only_digits(parcela):
            poligono, parcela = refcat_to_poligono_parcela(refcat)
        base = {
            "municipio": clean_text(text_path(dt, "nm")).upper(),
            "poligono": poligono,
            "parcela": parcela,
            "paraje": clean_text(text_path(lorus, "npa")).upper(),
        }
        sprs = [element for element in bico.iter() if local_name(element.tag) == "spr"]
        if not sprs:
            rows.append(
                {
                    **base,
                    "subparcela": "000A",
                    "cultivo_codigo": "",
                    "cultivo": "",
                    "intensidad_productiva": "",
                    "superficie_subparcela_m2": "",
                }
            )
            continue
        for spr in sprs:
            dspr = first_child(spr, "dspr")
            rows.append(
                {
                    **base,
                    "subparcela": format_subparcela(text_path(spr, "cspr")),
                    "cultivo_codigo": clean_text(text_path(dspr, "ccc")).upper(),
                    "cultivo": clean_text(text_path(dspr, "dcc")).upper(),
                    "intensidad_productiva": clean_text(text_path(dspr, "ip")),
                    "superficie_subparcela_m2": clean_text(text_path(dspr, "ssp")),
                }
            )
    return rows, "" if rows else "Catastro no devolvio subparcelas"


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


def feature_collection(features: list[GeometryFeature], selected_id: str = "") -> dict[str, object]:
    geo_features = []
    for feature in features:
        properties = dict(feature.properties)
        properties["selected"] = "1" if selected_id and feature.local_id == selected_id else "0"
        geo_features.append({"type": "Feature", "geometry": feature.geometry, "properties": properties})
    return {"type": "FeatureCollection", "features": geo_features}


def bbox_to_wgs84(bounds: tuple[float, float, float, float]) -> tuple[float, float, float, float]:
    xmin, ymin, xmax, ymax = bounds
    lon1, lat1 = TRANSFORMER_TO_WGS84.transform(xmin, ymin)
    lon2, lat2 = TRANSFORMER_TO_WGS84.transform(xmax, ymax)
    return min(lon1, lon2), min(lat1, lat2), max(lon1, lon2), max(lat1, lat2)


def combined_bbox(features: list[GeometryFeature]) -> tuple[float, float, float, float]:
    xs_min = [feature.bbox[0] for feature in features if feature.bbox != (0.0, 0.0, 0.0, 0.0)]
    ys_min = [feature.bbox[1] for feature in features if feature.bbox != (0.0, 0.0, 0.0, 0.0)]
    xs_max = [feature.bbox[2] for feature in features if feature.bbox != (0.0, 0.0, 0.0, 0.0)]
    ys_max = [feature.bbox[3] for feature in features if feature.bbox != (0.0, 0.0, 0.0, 0.0)]
    if not xs_min:
        return 0.0, 0.0, 0.0, 0.0
    return min(xs_min), min(ys_min), max(xs_max), max(ys_max)


class CatastroApiClient:
    def __init__(self, script_dir: Path) -> None:
        self.script_dir = script_dir
        self.cache_dir = script_dir / ".catastro_cache_api"
        self.wfs_cache_dir = self.cache_dir / "wfs"
        self.dnprc_cache_dir = self.cache_dir / "dnprc"
        self.output_dir = script_dir / "resultados_poligonos_api"
        self.ssl_context = build_ssl_context()

    def load_zonings(
        self,
        municipio_name: str,
        radius_km: float,
        timeout: float,
        delay: float,
        force: bool,
        progress: Callable[[int, int, str], None] | None = None,
    ) -> tuple[list[GeometryFeature], list[str]]:
        municipio = MUNICIPIOS[municipio_name]
        bbox = bbox_from_center(municipio["center_25830"], radius_km) if radius_km > 0 else municipio["bbox_25830"]
        tiles = list(iter_tiles(bbox))
        features_by_id: dict[str, GeometryFeature] = {}
        errors: list[str] = []
        prefix = str(municipio["zoning_prefix"])

        for index, tile in enumerate(tiles, start=1):
            if progress:
                progress(index, len(tiles), f"tesela {index}/{len(tiles)}")
            url = wfs_bbox_url(*tile)
            xml_text, fetch_error = fetch_url_text(
                url=url,
                cache_dir=self.wfs_cache_dir,
                timeout=timeout,
                retries=3,
                delay=delay,
                force=force,
                ssl_context=self.ssl_context,
            )
            if fetch_error:
                errors.append(f"{tile}: {fetch_error}")
                continue
            features, parse_error = parse_wfs_features(xml_text, "CadastralZoning")
            if parse_error:
                errors.append(f"{tile}: {parse_error}")
                continue
            for feature in features:
                if feature.local_id.startswith(prefix):
                    features_by_id[feature.local_id] = feature

        zonings = sorted(features_by_id.values(), key=lambda item: item.local_id)
        return zonings, errors

    def load_parcels_for_zoning(
        self,
        cod_zona: str,
        timeout: float,
        delay: float,
        force: bool,
    ) -> tuple[list[GeometryFeature], str]:
        url = wfs_parcels_by_zoning_url(cod_zona)
        xml_text, fetch_error = fetch_url_text(
            url=url,
            cache_dir=self.wfs_cache_dir,
            timeout=timeout,
            retries=3,
            delay=delay,
            force=force,
            ssl_context=self.ssl_context,
        )
        if fetch_error:
            return [], fetch_error
        return parse_wfs_features(xml_text, "CadastralParcel")

    def load_subparcelas_for_refcat(
        self,
        refcat: str,
        timeout: float,
        delay: float,
        force: bool,
    ) -> tuple[list[dict[str, str]], str]:
        url = dnprc_url(refcat)
        xml_text, fetch_error = fetch_url_text(
            url=url,
            cache_dir=self.dnprc_cache_dir,
            timeout=timeout,
            retries=3,
            delay=delay,
            force=force,
            ssl_context=self.ssl_context,
        )
        if fetch_error:
            return [], fetch_error
        return parse_dnprc_subparcelas(xml_text, refcat)

    def build_records_for_zoning(
        self,
        municipio_name: str,
        zoning: GeometryFeature,
        timeout: float,
        delay: float,
        force: bool,
        progress: Callable[[int, int, str], None] | None = None,
    ) -> tuple[list[GeometryFeature], list[SubparcelaRecord], Path, Path]:
        parcels, parcel_error = self.load_parcels_for_zoning(zoning.local_id, timeout, delay, force)
        if parcel_error:
            raise ValueError(f"No se pudieron obtener parcelas de {zoning.local_id}: {parcel_error}")
        if not parcels:
            raise ValueError(f"Catastro no devolvio parcelas para {zoning.local_id}")

        rows: list[SubparcelaRecord] = []
        for index, parcel in enumerate(parcels, start=1):
            refcat = normalize_refcat(parcel.properties.get("refcat", parcel.local_id))
            poligono, parcela_code = refcat_to_poligono_parcela(refcat)
            if progress:
                progress(index, len(parcels), refcat)
            sub_rows, sub_error = self.load_subparcelas_for_refcat(refcat, timeout, delay, force)
            if not sub_rows:
                sub_rows = [
                    {
                        "municipio": municipio_name.split("(", 1)[0].strip().upper(),
                        "poligono": poligono or zoning.label,
                        "parcela": parcela_code or parcel.properties.get("label", ""),
                        "subparcela": "000A",
                        "paraje": "",
                        "cultivo_codigo": "",
                        "cultivo": "",
                        "intensidad_productiva": "",
                        "superficie_subparcela_m2": "",
                    }
                ]
            for sub_row in sub_rows:
                rows.append(
                    SubparcelaRecord(
                        municipio=sub_row.get("municipio", "") or municipio_name.split("(", 1)[0].strip().upper(),
                        cod_zona=zoning.local_id,
                        poligono=normalize_poligono(sub_row.get("poligono", poligono or zoning.label)),
                        refcat=refcat,
                        parcela=normalize_parcela(sub_row.get("parcela", parcela_code or parcel.properties.get("label", ""))),
                        subparcela=format_subparcela(sub_row.get("subparcela", "")),
                        paraje=sub_row.get("paraje", ""),
                        cultivo_codigo=sub_row.get("cultivo_codigo", ""),
                        cultivo=sub_row.get("cultivo", ""),
                        intensidad_productiva=sub_row.get("intensidad_productiva", ""),
                        superficie_subparcela_m2=sub_row.get("superficie_subparcela_m2", ""),
                        area_parcela_m2=parcel.properties.get("area_m2", ""),
                        fuente="WFS GetParcelsByZoning + Consulta_DNPRC",
                        error=sub_error,
                    )
                )

        self.output_dir.mkdir(parents=True, exist_ok=True)
        csv_path = self.output_dir / f"{zoning.local_id}_parcelas_subparcelas.csv"
        with csv_path.open("w", encoding="utf-8-sig", newline="") as file:
            writer = csv.DictWriter(file, fieldnames=CSV_COLUMNS)
            writer.writeheader()
            for row in rows:
                writer.writerow(row.as_dict())

        map_path = self.write_map(
            zonings=[zoning],
            parcels=parcels,
            selected_zoning=zoning.local_id,
            output_name=f"mapa_{zoning.local_id}.html",
        )
        return parcels, rows, csv_path, map_path

    def write_map(
        self,
        zonings: list[GeometryFeature],
        parcels: list[GeometryFeature] | None = None,
        selected_zoning: str = "",
        output_name: str = "mapa_poligonos_api.html",
    ) -> Path:
        self.output_dir.mkdir(parents=True, exist_ok=True)
        output_path = self.output_dir / output_name
        all_features = zonings + (parcels or [])
        bounds_utm = combined_bbox(all_features)
        if bounds_utm == (0.0, 0.0, 0.0, 0.0):
            center = [39.13, -3.05]
            fit_bounds = None
        else:
            lon_min, lat_min, lon_max, lat_max = bbox_to_wgs84(bounds_utm)
            center = [(lat_min + lat_max) / 2, (lon_min + lon_max) / 2]
            fit_bounds = [[lat_min, lon_min], [lat_max, lon_max]]

        fmap = folium.Map(location=center, zoom_start=12, tiles="OpenStreetMap")
        if fit_bounds:
            fmap.fit_bounds(fit_bounds)

        if zonings:
            folium.GeoJson(
                feature_collection(zonings, selected_zoning),
                name="Poligonos WFS Catastro",
                style_function=lambda feature: {
                    "fillColor": "#f97316" if feature["properties"].get("selected") == "1" else "#2563eb",
                    "color": "#9a3412" if feature["properties"].get("selected") == "1" else "#1e3a8a",
                    "weight": 3 if feature["properties"].get("selected") == "1" else 1,
                    "fillOpacity": 0.35 if feature["properties"].get("selected") == "1" else 0.12,
                },
                highlight_function=lambda _feature: {"weight": 4, "fillOpacity": 0.35},
                tooltip=folium.GeoJsonTooltip(
                    fields=["local_id", "label", "area_m2"],
                    aliases=["Cod. zona", "Poligono", "Area aprox. m2"],
                    sticky=True,
                ),
                popup=folium.GeoJsonPopup(fields=["local_id", "label", "area_m2"]),
            ).add_to(fmap)

        if parcels:
            folium.GeoJson(
                feature_collection(parcels),
                name="Parcelas WFS Catastro",
                style_function=lambda _feature: {
                    "fillColor": "#16a34a",
                    "color": "#166534",
                    "weight": 1,
                    "fillOpacity": 0.20,
                },
                tooltip=folium.GeoJsonTooltip(
                    fields=["refcat", "label", "area_m2"],
                    aliases=["RefCat", "Parcela", "Area m2"],
                    sticky=True,
                ),
            ).add_to(fmap)

            folium.WmsTileLayer(
                url=WMS_CARTO_URL,
                name="Subparcelas Catastro WMS",
                layers="SUBPARCE,TXTSUBPARCE",
                styles="",
                fmt="image/png",
                transparent=True,
                version="1.1.1",
                attr="Direccion General del Catastro",
                overlay=True,
                control=True,
                show=True,
            ).add_to(fmap)

        folium.LayerControl(collapsed=False).add_to(fmap)
        fmap.save(str(output_path))
        return output_path


class CatastroApiApp:
    def __init__(self, root: tk.Tk, client: CatastroApiClient) -> None:
        self.root = root
        self.client = client
        self.events: queue.Queue[tuple[str, object]] = queue.Queue()
        self.zonings: list[GeometryFeature] = []
        self.zoning_summary: list[dict[str, str]] = []
        self.current_map_path: Path | None = None
        self.current_csv_path: Path | None = None

        self.municipio_var = tk.StringVar(value=DEFAULT_MUNICIPIO)
        self.radius_var = tk.StringVar(value="0")
        self.timeout_var = tk.StringVar(value="30")
        self.delay_var = tk.StringVar(value="0.10")
        self.force_var = tk.BooleanVar(value=False)
        self.search_var = tk.StringVar(value="")
        self.status_var = tk.StringVar(value="Sin SHP: pulse cargar para consultar el WFS de Catastro.")

        self.root.title(APP_NAME)
        self.root.geometry("1180x760")
        self.build_ui()
        self.root.after(100, self.poll_events)

    def build_ui(self) -> None:
        main = ttk.Frame(self.root, padding=10)
        main.pack(fill=tk.BOTH, expand=True)

        controls = ttk.LabelFrame(main, text="Consulta API Catastro")
        controls.pack(fill=tk.X)
        controls.columnconfigure(1, weight=1)

        ttk.Label(controls, text="Municipio").grid(row=0, column=0, padx=4, pady=4, sticky=tk.W)
        ttk.Combobox(
            controls,
            textvariable=self.municipio_var,
            values=list(MUNICIPIOS.keys()),
            state="readonly",
            width=36,
        ).grid(row=0, column=1, padx=4, pady=4, sticky=tk.W)

        ttk.Label(controls, text="Radio km (0 = bbox municipio)").grid(row=0, column=2, padx=4, pady=4, sticky=tk.W)
        ttk.Entry(controls, textvariable=self.radius_var, width=8).grid(row=0, column=3, padx=4, pady=4, sticky=tk.W)
        ttk.Label(controls, text="Timeout").grid(row=0, column=4, padx=4, pady=4, sticky=tk.W)
        ttk.Entry(controls, textvariable=self.timeout_var, width=8).grid(row=0, column=5, padx=4, pady=4, sticky=tk.W)
        ttk.Label(controls, text="Pausa").grid(row=0, column=6, padx=4, pady=4, sticky=tk.W)
        ttk.Entry(controls, textvariable=self.delay_var, width=8).grid(row=0, column=7, padx=4, pady=4, sticky=tk.W)
        ttk.Checkbutton(controls, text="Ignorar cache", variable=self.force_var).grid(row=0, column=8, padx=4, pady=4, sticky=tk.W)

        action_bar = ttk.Frame(main)
        action_bar.pack(fill=tk.X, pady=(8, 6))
        self.load_button = ttk.Button(action_bar, text="Cargar poligonos desde WFS", command=self.load_zonings)
        self.load_button.pack(side=tk.LEFT, padx=(0, 6))
        self.map_button = ttk.Button(action_bar, text="Abrir mapa", command=self.open_current_map, state=tk.DISABLED)
        self.map_button.pack(side=tk.LEFT, padx=6)
        self.fetch_button = ttk.Button(action_bar, text="Obtener parcelas y subparcelas", command=self.fetch_selected, state=tk.DISABLED)
        self.fetch_button.pack(side=tk.LEFT, padx=6)
        self.csv_button = ttk.Button(action_bar, text="Abrir CSV generado", command=self.open_current_csv, state=tk.DISABLED)
        self.csv_button.pack(side=tk.LEFT, padx=6)
        ttk.Label(action_bar, text="Filtrar poligono").pack(side=tk.LEFT, padx=(24, 4))
        search = ttk.Entry(action_bar, textvariable=self.search_var, width=14)
        search.pack(side=tk.LEFT)
        search.bind("<KeyRelease>", lambda _event: self.populate_zonings())

        panes = ttk.PanedWindow(main, orient=tk.HORIZONTAL)
        panes.pack(fill=tk.BOTH, expand=True)
        left = ttk.LabelFrame(panes, text="Poligonos WFS")
        right = ttk.LabelFrame(panes, text="Subparcelas por RefCat")
        panes.add(left, weight=1)
        panes.add(right, weight=2)

        self.zonings_tree = ttk.Treeview(
            left,
            columns=("cod_zona", "poligono", "area_ha", "centro"),
            show="headings",
            height=24,
            selectmode="browse",
        )
        self.setup_tree(
            self.zonings_tree,
            {
                "cod_zona": ("Cod. zona", 120),
                "poligono": ("Poligono", 80),
                "area_ha": ("Area ha", 90),
                "centro": ("Centro lon,lat", 150),
            },
        )
        self.zonings_tree.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)
        self.zonings_tree.bind("<Double-1>", lambda _event: self.fetch_selected())

        self.results_tree = ttk.Treeview(
            right,
            columns=("refcat", "parcela", "subparcela", "paraje", "cultivo", "superficie", "error"),
            show="headings",
            height=24,
        )
        self.setup_tree(
            self.results_tree,
            {
                "refcat": ("RefCat", 130),
                "parcela": ("Parcela", 80),
                "subparcela": ("Subparcela", 90),
                "paraje": ("Paraje", 160),
                "cultivo": ("Cultivo", 230),
                "superficie": ("Sup. subp. m2", 110),
                "error": ("Error", 240),
            },
        )
        self.results_tree.pack(fill=tk.BOTH, expand=True, padx=6, pady=6)

        bottom = ttk.Frame(main)
        bottom.pack(fill=tk.X, pady=(6, 0))
        self.progress = ttk.Progressbar(bottom, orient=tk.HORIZONTAL, mode="determinate")
        self.progress.pack(fill=tk.X, side=tk.TOP)
        ttk.Label(bottom, textvariable=self.status_var).pack(fill=tk.X, side=tk.TOP, pady=(4, 0))

    @staticmethod
    def setup_tree(tree: ttk.Treeview, columns: dict[str, tuple[str, int]]) -> None:
        for column, (title, width) in columns.items():
            tree.heading(column, text=title)
            tree.column(column, width=width, anchor=tk.W, stretch=True)
        y_scroll = ttk.Scrollbar(tree.master, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=y_scroll.set)
        y_scroll.pack(side=tk.RIGHT, fill=tk.Y)

    def parse_common_inputs(self) -> tuple[float, float, float]:
        try:
            radius = float(self.radius_var.get().replace(",", "."))
            timeout = float(self.timeout_var.get().replace(",", "."))
            delay = float(self.delay_var.get().replace(",", "."))
        except ValueError as exc:
            raise ValueError("Radio, timeout y pausa deben ser numericos.") from exc
        return radius, timeout, delay

    def run_worker(self, event_name: str, target: Callable[[], object]) -> None:
        self.set_busy(True)

        def worker() -> None:
            try:
                self.events.put((event_name, target()))
            except Exception as exc:  # pragma: no cover - shown in GUI
                self.events.put(("error", exc))

        threading.Thread(target=worker, daemon=True).start()

    def load_zonings(self) -> None:
        try:
            radius, timeout, delay = self.parse_common_inputs()
        except ValueError as exc:
            messagebox.showerror(APP_NAME, str(exc))
            return
        self.clear_tree(self.results_tree)
        self.status_var.set("Consultando CP:CadastralZoning en el WFS de Catastro...")
        self.progress.configure(value=0, maximum=100, mode="determinate")

        def progress(done: int, total: int, label: str) -> None:
            self.events.put(("progress", (done, total, label)))

        def work() -> tuple[list[GeometryFeature], list[str], Path]:
            zonings, errors = self.client.load_zonings(
                municipio_name=self.municipio_var.get(),
                radius_km=radius,
                timeout=timeout,
                delay=delay,
                force=bool(self.force_var.get()),
                progress=progress,
            )
            if not zonings:
                joined = "\n".join(errors[:5])
                raise ValueError(f"No se encontraron poligonos. {joined}")
            map_path = self.client.write_map(zonings, output_name="mapa_poligonos_api.html")
            return zonings, errors, map_path

        self.run_worker("zonings_loaded", work)

    def fetch_selected(self) -> None:
        selected = self.selected_zoning_id()
        if not selected:
            messagebox.showinfo(APP_NAME, "Seleccione un poligono.")
            return
        zoning = next((item for item in self.zonings if item.local_id == selected), None)
        if zoning is None:
            messagebox.showinfo(APP_NAME, "El poligono seleccionado no esta cargado.")
            return
        try:
            _radius, timeout, delay = self.parse_common_inputs()
        except ValueError as exc:
            messagebox.showerror(APP_NAME, str(exc))
            return
        self.clear_tree(self.results_tree)
        self.status_var.set(f"Consultando parcelas de {selected} y subparcelas por RefCat...")
        self.progress.configure(value=0, maximum=100, mode="determinate")

        def progress(done: int, total: int, label: str) -> None:
            self.events.put(("progress", (done, total, label)))

        def work() -> tuple[list[GeometryFeature], list[SubparcelaRecord], Path, Path, GeometryFeature]:
            parcels, rows, csv_path, map_path = self.client.build_records_for_zoning(
                municipio_name=self.municipio_var.get(),
                zoning=zoning,
                timeout=timeout,
                delay=delay,
                force=bool(self.force_var.get()),
                progress=progress,
            )
            return parcels, rows, csv_path, map_path, zoning

        self.run_worker("records_loaded", work)

    def poll_events(self) -> None:
        try:
            while True:
                event, payload = self.events.get_nowait()
                if event == "progress":
                    done, total, label = payload  # type: ignore[misc]
                    self.progress.configure(maximum=max(total, 1), value=done)
                    self.status_var.set(f"{done}/{total}: {label}")
                elif event == "zonings_loaded":
                    self.on_zonings_loaded(payload)  # type: ignore[arg-type]
                elif event == "records_loaded":
                    self.on_records_loaded(payload)  # type: ignore[arg-type]
                elif event == "error":
                    self.on_error(payload)  # type: ignore[arg-type]
        except queue.Empty:
            pass
        self.root.after(100, self.poll_events)

    def on_zonings_loaded(self, payload: tuple[list[GeometryFeature], list[str], Path]) -> None:
        self.zonings, errors, self.current_map_path = payload
        self.zoning_summary = [
            {
                "cod_zona": feature.local_id,
                "poligono": feature.label,
                "area_ha": f"{feature.area_m2 / 10000:.2f}" if feature.area_m2 else "",
                "centro": f"{feature.center[0]:.5f}, {feature.center[1]:.5f}",
            }
            for feature in self.zonings
        ]
        self.populate_zonings()
        self.map_button.configure(state=tk.NORMAL)
        self.fetch_button.configure(state=tk.NORMAL)
        self.set_busy(False)
        suffix = f" Errores de teselas: {len(errors)}." if errors else ""
        self.status_var.set(f"{len(self.zonings)} poligonos cargados desde WFS.{suffix}")
        self.open_current_map()

    def on_records_loaded(
        self,
        payload: tuple[list[GeometryFeature], list[SubparcelaRecord], Path, Path, GeometryFeature],
    ) -> None:
        _parcels, rows, self.current_csv_path, self.current_map_path, zoning = payload
        self.populate_results(rows)
        self.csv_button.configure(state=tk.NORMAL)
        self.map_button.configure(state=tk.NORMAL)
        self.set_busy(False)
        self.status_var.set(
            f"{zoning.local_id}: {len(rows)} registros exportados a {self.current_csv_path}"
        )
        self.open_current_map()

    def on_error(self, exc: Exception) -> None:
        self.set_busy(False)
        self.progress.configure(value=0)
        self.status_var.set(f"Error: {exc}")
        messagebox.showerror(APP_NAME, str(exc))

    def selected_zoning_id(self) -> str:
        selected = self.zonings_tree.selection()
        if not selected:
            return ""
        values = self.zonings_tree.item(selected[0], "values")
        return clean_text(values[0]) if values else ""

    def populate_zonings(self) -> None:
        self.clear_tree(self.zonings_tree)
        query = clean_text(self.search_var.get()).lower()
        for row in self.zoning_summary:
            haystack = f"{row['cod_zona']} {row['poligono']}".lower()
            if query and query not in haystack:
                continue
            self.zonings_tree.insert(
                "",
                tk.END,
                values=(row["cod_zona"], row["poligono"], row["area_ha"], row["centro"]),
            )

    def populate_results(self, rows: list[SubparcelaRecord]) -> None:
        self.clear_tree(self.results_tree)
        for row in rows:
            self.results_tree.insert(
                "",
                tk.END,
                values=(
                    row.refcat,
                    row.parcela,
                    row.subparcela,
                    row.paraje,
                    row.cultivo,
                    row.superficie_subparcela_m2,
                    row.error,
                ),
            )

    @staticmethod
    def clear_tree(tree: ttk.Treeview) -> None:
        for item in tree.get_children():
            tree.delete(item)

    def open_current_map(self) -> None:
        if self.current_map_path and self.current_map_path.exists():
            webbrowser.open(self.current_map_path.resolve().as_uri())

    def open_current_csv(self) -> None:
        if self.current_csv_path and self.current_csv_path.exists():
            webbrowser.open(self.current_csv_path.resolve().as_uri())

    def set_busy(self, busy: bool) -> None:
        state = tk.DISABLED if busy else tk.NORMAL
        self.load_button.configure(state=state)
        self.map_button.configure(state=state if self.current_map_path else tk.DISABLED)
        self.fetch_button.configure(state=state if self.zonings else tk.DISABLED)
        self.csv_button.configure(state=state if self.current_csv_path else tk.DISABLED)


def main() -> int:
    script_dir = Path(__file__).resolve().parents[3] / "Obtener nuevos campos API"
    client = CatastroApiClient(script_dir)
    root = tk.Tk()
    CatastroApiApp(root, client)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
