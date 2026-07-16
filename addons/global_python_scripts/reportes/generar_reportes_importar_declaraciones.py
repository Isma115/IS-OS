#!/usr/bin/env python3
"""Genera reportes TXT derivados del importador de declaraciones."""

from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[3]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from addons.global_python_scripts.declaraciones import importar_declaraciones as importer


REPORT_METADATA = {
    "casos_extranos_declaraciones": {
        "title": "Casos extranos declaraciones",
        "description": (
            "Detecta filas del Excel que no generan declaracion o requieren revision por refcat, "
            "parcela, area, cultivo, riego o contador."
        ),
    },
    "excel_parcelas_padre_poligonos": {
        "title": "Reporte parcelas/poligonos",
        "description": (
            "Resume el cruce del Excel de declaraciones contra parcelas padre y poligonos de cultivo, "
            "incluyendo filas ignoradas, avisos y declaraciones faltantes."
        ),
    },
}


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Genera reportes TXT del flujo de importar declaraciones.")
    parser.add_argument("--report", choices=sorted(REPORT_METADATA), required=True, help=argparse.SUPPRESS)
    parser.add_argument("--output", required=True, help=argparse.SUPPRESS)
    return parser.parse_args()


def resolve_env_path() -> Path:
    configured = os.environ.get("HIDRASMART_ENV_PATH") or os.environ.get("HIDRASMART_GLOBAL_ENV")
    return importer.resolve_env_file(configured)


def build_import_context() -> tuple[list[importer.DatabasePlan], list[importer.ExcelUseRow], list[str]]:
    env = importer.load_env(resolve_env_path())
    excel_path = importer.default_excel_path().expanduser().resolve()
    ignore_path = importer.default_ignore_path().expanduser().resolve()
    ignored_refcats = importer.load_ignored_refcats(ignore_path)
    return importer.build_all_plans(
        env,
        excel_path,
        importer.parse_databases("all"),
        None,
        importer.DEFAULT_ESTADO_PRESENTADO,
        importer.DEFAULT_ESTADO_NO_PRESENTADO,
        ignored_refcats,
        importer.DEFAULT_CLIENT_COLUMN,
        True,
        False,
        False,
        lambda message: print(message, flush=True),
    )


def build_report_text(report: str) -> str:
    plans, not_found_rows, excel_warnings = build_import_context()
    if report == "casos_extranos_declaraciones":
        body = importer.build_gui_missing_declarations_text(plans, not_found_rows, excel_warnings)
        return with_report_intro(report, body)
    if report == "excel_parcelas_padre_poligonos":
        summary = importer.build_gui_summary_text(plans, excel_warnings).strip()
        warnings = importer.build_gui_warnings_text(plans, excel_warnings).strip()
        missing = importer.build_gui_missing_declarations_text(plans, not_found_rows, excel_warnings).strip()
        body = "\n\n".join(["REPORTE PARCELAS/POLIGONOS", summary, warnings, missing]).rstrip() + "\n"
        return with_report_intro(report, body)
    raise ValueError(f"Reporte no soportado: {report}")


def with_report_intro(report: str, body: str) -> str:
    metadata = REPORT_METADATA[report]
    intro = (
        f"Reporte: {metadata['title']}\n"
        f"Que reporta este TXT: {metadata['description']}\n\n"
    )
    return intro + body


def main() -> int:
    args = parse_args()
    output_path = Path(args.output).expanduser().resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    text = build_report_text(args.report)
    output_path.write_text(text, encoding="utf-8")
    print(f"TXT generado: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
