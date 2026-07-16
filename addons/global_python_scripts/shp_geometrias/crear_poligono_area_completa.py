#!/usr/bin/env python3
"""Crea una capa con una sola entidad a partir del area actualizada de un sector."""

from __future__ import annotations

import argparse
from pathlib import Path

import geopandas as gpd
import pandas as pd
from shapely import concave_hull

try:
    from shapely import make_valid
except ImportError:  # Shapely < 2
    make_valid = None


SCRIPT_DIR = Path(__file__).resolve().parents[3] / "Actualizacion SHP"
DEFAULT_SECTOR_INPUT = (
    SCRIPT_DIR
    / "output_parcelas"
    / "sincronizadas"
    / "argamasilla"
    / "ParcelasZZRRPenarroya_Sector.shp"
)
DEFAULT_UPDATED_ROOT = SCRIPT_DIR / "input_parcelas" / "actualizadas"
DEFAULT_OUTPUT = (
    SCRIPT_DIR
    / "balsas"
    / "balsas.SHP"
)
STALE_INDEX_SUFFIXES = {".sbn", ".sbx", ".qix", ".fbn", ".fbx", ".ain", ".aih"}
REFCAT_FIELD = "REFCAT"
DEFAULT_CONCAVE_RATIO = 0.03


def fix_geometry(geometry):
    if geometry is None or geometry.is_empty:
        return geometry
    if geometry.is_valid:
        return geometry
    if make_valid is not None:
        return make_valid(geometry)
    return geometry.buffer(0)


def remove_existing_shapefile(output_shp: Path) -> None:
    for path in output_shp.parent.glob(f"{output_shp.stem}.*"):
        if path.is_file():
            path.unlink()


def remove_stale_indexes(output_shp: Path) -> None:
    for path in output_shp.parent.glob(f"{output_shp.stem}.*"):
        if path.suffix.lower() in STALE_INDEX_SUFFIXES:
            path.unlink()


def enforce_requested_shp_name(output_shp: Path) -> None:
    for path in output_shp.parent.iterdir():
        if path.name.lower() == output_shp.name.lower() and path.name != output_shp.name:
            tmp_path = output_shp.with_name(f".{output_shp.stem}_casefix_tmp{path.suffix}")
            path.rename(tmp_path)
            tmp_path.rename(output_shp)
            return


def clean_refcat(value) -> str:
    return "" if value is None else str(value).strip()


def find_shapefiles(paths: list[Path]) -> list[Path]:
    shapefiles: list[Path] = []
    for path in paths:
        if path.is_file():
            shapefiles.append(path)
            continue
        if path.is_dir():
            shapefiles.extend(sorted(path.rglob("*.shp")))
            shapefiles.extend(sorted(path.rglob("*.SHP")))
            continue
        raise FileNotFoundError(f"No existe la ruta de actualizadas: {path}")

    unique = sorted({path.resolve() for path in shapefiles})
    if not unique:
        raise FileNotFoundError("No se ha encontrado ningun SHP actualizado.")
    return unique


def read_updated_layers(paths: list[Path], crs) -> gpd.GeoDataFrame:
    frames: list[gpd.GeoDataFrame] = []
    for shp_path in find_shapefiles(paths):
        gdf = gpd.read_file(shp_path)
        if gdf.crs != crs:
            gdf = gdf.to_crs(crs)
        gdf["ORIGEN_SHP"] = str(shp_path.relative_to(SCRIPT_DIR) if shp_path.is_relative_to(SCRIPT_DIR) else shp_path)
        frames.append(gdf)

    return gpd.GeoDataFrame(pd.concat(frames, ignore_index=True), crs=crs)


def select_updated_sector_parcels(
    sector_gdf: gpd.GeoDataFrame,
    updated_gdf: gpd.GeoDataFrame,
    selection_buffer: float,
    min_area_ratio: float,
) -> gpd.GeoDataFrame:
    if REFCAT_FIELD not in sector_gdf.columns:
        raise ValueError(f"La capa sectorial no tiene campo {REFCAT_FIELD}.")
    if REFCAT_FIELD not in updated_gdf.columns:
        raise ValueError(f"Alguna capa actualizada no tiene campo {REFCAT_FIELD}.")

    sector_refcats = {
        clean_refcat(value)
        for value in sector_gdf[REFCAT_FIELD]
        if clean_refcat(value)
    }
    updated_refcats = updated_gdf[REFCAT_FIELD].map(clean_refcat)
    by_refcat = updated_refcats.isin(sector_refcats)

    sector_geometry = build_full_area_geometry(sector_gdf, "disolver")
    selection_geometry = (
        sector_geometry.buffer(selection_buffer)
        if selection_buffer > 0
        else sector_geometry
    )

    candidate_indexes = updated_gdf.sindex.query(selection_geometry, predicate="intersects")
    candidates = updated_gdf.iloc[candidate_indexes].copy()
    candidate_area = candidates.geometry.area.replace(0, pd.NA)
    intersection_area = candidates.geometry.intersection(selection_geometry).area
    overlap_ratio = intersection_area / candidate_area

    spatial_indexes = candidates.index[overlap_ratio.fillna(0) >= min_area_ratio]
    selected = updated_gdf.loc[by_refcat | updated_gdf.index.isin(spatial_indexes)].copy()
    selected = selected[selected.geometry.notna() & ~selected.geometry.is_empty]
    if selected.empty:
        raise ValueError("No se ha seleccionado ninguna parcela actualizada para el sector.")
    return selected


def build_full_area_geometry(
    gdf: gpd.GeoDataFrame,
    mode: str,
    concave_ratio: float = DEFAULT_CONCAVE_RATIO,
):
    geometries = gdf.geometry.dropna()
    geometries = geometries[~geometries.is_empty]
    if geometries.empty:
        raise ValueError("El SHP de entrada no contiene geometria util.")

    fixed = geometries.apply(fix_geometry)
    dissolved = fixed.union_all() if hasattr(fixed, "union_all") else fixed.unary_union

    if mode == "forma-rellena":
        for ratio in (concave_ratio, 0.03, 0.05, 0.1, 0.2, 0.5, 1.0):
            filled = concave_hull(dissolved, ratio=ratio, allow_holes=False)
            if dissolved.difference(filled).area <= 0.01:
                return filled
        return filled
    if mode == "disolver":
        return dissolved
    if mode == "envolvente-convexa":
        return dissolved.convex_hull
    if mode == "rectangulo":
        return dissolved.envelope

    raise ValueError(f"Modo no soportado: {mode}")


def create_full_area_layer(
    sector_shp: Path,
    output_shp: Path,
    mode: str,
    concave_ratio: float,
) -> None:
    if not sector_shp.exists():
        raise FileNotFoundError(f"No existe el SHP sectorial de entrada: {sector_shp}")

    gdf = gpd.read_file(sector_shp)
    geometry = build_full_area_geometry(gdf, mode, concave_ratio)
    area_m2 = float(geometry.area)

    output_gdf = gpd.GeoDataFrame(
        pd.DataFrame(
            [
                {
                    "NOMBRE": "AREA_COMPLETA",
                    "MODO": mode,
                    "N_PARC": int(len(gdf)),
                    "N_PARTES": len(geometry.geoms) if hasattr(geometry, "geoms") else 1,
                    "AREA_M2": area_m2,
                    "AREA_HA": area_m2 / 10000,
                    "CONCAVE": concave_ratio,
                }
            ]
        ),
        geometry=[geometry],
        crs=gdf.crs,
    )

    output_shp.parent.mkdir(parents=True, exist_ok=True)
    remove_existing_shapefile(output_shp)
    output_gdf.to_file(output_shp, driver="ESRI Shapefile", encoding="UTF-8")
    enforce_requested_shp_name(output_shp)
    remove_stale_indexes(output_shp)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Genera balsas.SHP como una sola entidad que rodea todas las parcelas "
            "de ParcelasZZRRPenarroya_Sector y queda rellena por dentro."
        )
    )
    parser.add_argument(
        "--sector",
        type=Path,
        default=DEFAULT_SECTOR_INPUT,
        help=f"SHP sectorial de referencia. Por defecto: {DEFAULT_SECTOR_INPUT}",
    )
    parser.add_argument(
        "--salida",
        type=Path,
        default=DEFAULT_OUTPUT,
        help=f"SHP de salida. Por defecto: {DEFAULT_OUTPUT}",
    )
    parser.add_argument(
        "--modo",
        choices=("forma-rellena", "disolver", "envolvente-convexa", "rectangulo"),
        default="forma-rellena",
        help=(
            "'forma-rellena' crea un unico Polygon con la forma exterior y sin "
            "huecos; 'disolver' conserva exactamente el area real de las parcelas; "
            "'envolvente-convexa' cubre toda la extension; 'rectangulo' crea el "
            "rectangulo de extension."
        ),
    )
    parser.add_argument(
        "--concavidad",
        type=float,
        default=DEFAULT_CONCAVE_RATIO,
        help=(
            "Ratio de la envolvente concava para --modo forma-rellena. "
            "Valores bajos siguen mas la forma; valores altos rellenan mas. "
            f"Por defecto: {DEFAULT_CONCAVE_RATIO}."
        ),
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    create_full_area_layer(
        args.sector.resolve(),
        args.salida.resolve(),
        args.modo,
        args.concavidad,
    )
    print(f"Capa creada: {args.salida.resolve()}")


if __name__ == "__main__":
    main()
