#!/usr/bin/env python3
"""Restaura una copia de seguridad ZIP del SHP desactualizado."""

from __future__ import annotations

import argparse
import shutil
import zipfile
from pathlib import Path


SCRIPT_DIR = Path(__file__).resolve().parents[3] / "Actualizacion SHP"
DEFAULT_SHP = (
    SCRIPT_DIR
    / "Parcelas_Argamasilla_Desactualizada"
    / "ParcelasZZRRPenarroya_Sector.shp"
)
BACKUP_PATTERN = "ParcelasZZRRPenarroya_Sector_backup_*.zip"


def shapefile_components(shp_path: Path) -> list[Path]:
    return sorted(path for path in shp_path.parent.glob(f"{shp_path.stem}.*") if path.is_file())


def find_backups(shp_path: Path) -> list[Path]:
    return sorted(shp_path.parent.glob(f"{shp_path.stem}_backup_*.zip"), reverse=True)


def choose_backup(backups: list[Path]) -> Path:
    if len(backups) == 1:
        return backups[0]

    print("Copias de seguridad disponibles:")
    for index, backup in enumerate(backups, start=1):
        size_mb = backup.stat().st_size / (1024 * 1024)
        print(f"{index}. {backup.name} ({size_mb:.2f} MB)")

    while True:
        answer = input("Numero de copia a restaurar: ").strip()
        if answer.isdigit() and 1 <= int(answer) <= len(backups):
            return backups[int(answer) - 1]
        print(f"Seleccion no valida. Escribe un numero entre 1 y {len(backups)}.")


def ask_yes_no(question: str) -> bool:
    while True:
        answer = input(f"{question} [s/N]: ").strip().lower()
        if answer in {"s", "si", "sí", "y", "yes"}:
            return True
        if answer in {"", "n", "no"}:
            return False
        print("Respuesta no valida. Escribe 's' para si o 'n' para no.")


def restore_backup(backup_path: Path, shp_path: Path) -> None:
    if not backup_path.exists():
        raise FileNotFoundError(f"No existe la copia de seguridad: {backup_path}")
    if not zipfile.is_zipfile(backup_path):
        raise ValueError(f"No es un ZIP valido: {backup_path}")

    with zipfile.ZipFile(backup_path) as backup:
        names = backup.namelist()
        required = {f"{shp_path.stem}.shp", f"{shp_path.stem}.shx", f"{shp_path.stem}.dbf"}
        missing = required - set(names)
        if missing:
            raise ValueError(
                "La copia de seguridad no contiene componentes obligatorios: "
                + ", ".join(sorted(missing))
            )

        tmp_dir = shp_path.parent / f".restore_{shp_path.stem}"
        if tmp_dir.exists():
            shutil.rmtree(tmp_dir)
        tmp_dir.mkdir()

        try:
            backup.extractall(tmp_dir)
            for component in shapefile_components(shp_path):
                component.unlink()
            for restored in tmp_dir.iterdir():
                if restored.is_file():
                    shutil.move(str(restored), shp_path.parent / restored.name)
        finally:
            if tmp_dir.exists():
                shutil.rmtree(tmp_dir)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Restaura una copia de seguridad ZIP del SHP desactualizado."
    )
    parser.add_argument(
        "--shp",
        type=Path,
        default=DEFAULT_SHP,
        help=f"SHP a restaurar. Por defecto: {DEFAULT_SHP}",
    )
    parser.add_argument(
        "--backup",
        type=Path,
        help="Ruta al ZIP de copia de seguridad. Si no se indica, se buscan backups en la carpeta del SHP.",
    )
    parser.add_argument(
        "--si",
        action="store_true",
        help="Restaura sin pedir confirmacion.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    shp_path = args.shp.resolve()

    if args.backup:
        backup_path = args.backup.resolve()
    else:
        backups = find_backups(shp_path)
        if not backups:
            raise SystemExit(
                f"No se han encontrado copias con patron {BACKUP_PATTERN} en {shp_path.parent}"
            )
        backup_path = choose_backup(backups)

    print(f"SHP destino: {shp_path}")
    print(f"Copia a restaurar: {backup_path}")

    if not args.si and not ask_yes_no("Quieres restaurar esta copia de seguridad?"):
        print("No se ha restaurado ninguna copia.")
        return

    restore_backup(backup_path, shp_path)
    print("Copia de seguridad restaurada correctamente.")


if __name__ == "__main__":
    main()
