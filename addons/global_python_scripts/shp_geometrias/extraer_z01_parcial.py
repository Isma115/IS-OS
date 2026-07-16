#!/usr/bin/env python3
"""
Extrae entradas completas de una primera parte ZIP multivolumen (.z01).

Limitacion importante:
    Un .z01 no suele contener el directorio central del ZIP; normalmente esta
    en la ultima parte (.zip). Por eso no se puede reconstruir todo el archivo
    sin las demas partes. Este script escanea cabeceras locales y recupera los
    ficheros completos que esten dentro de esta parte.

Uso:
    python3 extraer_z01_parcial.py 13_RA_23012026_SHP.z01
    python3 extraer_z01_parcial.py 13_RA_23012026_SHP.z01 -o recuperado
    python3 extraer_z01_parcial.py 13_RA_23012026_SHP.z01 --list
"""

from __future__ import annotations

import argparse
import binascii
import os
import struct
import sys
import zlib
from dataclasses import dataclass
from pathlib import Path, PurePosixPath


LOCAL_FILE_HEADER = b"PK\x03\x04"
SPLIT_MARKER = b"PK\x07\x08"
ZIP64_EXTRA_ID = 0x0001
CHUNK_SIZE = 1024 * 1024


@dataclass
class Entry:
    index: int
    header_offset: int
    data_offset: int
    name: str
    method: int
    flags: int
    crc32: int | None
    compressed_size: int | None
    uncompressed_size: int | None
    is_dir: bool
    truncated: bool = False
    extracted: bool = False
    skipped_reason: str | None = None


def decode_name(raw: bytes, flags: int) -> str:
    encoding = "utf-8" if flags & (1 << 11) else "cp437"
    return raw.decode(encoding, errors="replace")


def parse_zip64_extra(extra: bytes, compressed_size: int, uncompressed_size: int) -> tuple[int, int]:
    pos = 0
    csize = compressed_size
    usize = uncompressed_size

    while pos + 4 <= len(extra):
        header_id, data_size = struct.unpack_from("<HH", extra, pos)
        pos += 4
        data = extra[pos : pos + data_size]
        pos += data_size

        if header_id != ZIP64_EXTRA_ID:
            continue

        data_pos = 0
        if usize == 0xFFFFFFFF and data_pos + 8 <= len(data):
            usize = struct.unpack_from("<Q", data, data_pos)[0]
            data_pos += 8
        if csize == 0xFFFFFFFF and data_pos + 8 <= len(data):
            csize = struct.unpack_from("<Q", data, data_pos)[0]
        break

    return csize, usize


def safe_output_path(root: Path, entry_name: str) -> Path:
    normalized = entry_name.replace("\\", "/")
    pure = PurePosixPath(normalized)

    if pure.is_absolute() or any(part in ("", ".", "..") for part in pure.parts):
        raise ValueError("ruta insegura dentro del ZIP")

    output = root.joinpath(*pure.parts).resolve()
    root_resolved = root.resolve()

    try:
        output.relative_to(root_resolved)
    except ValueError as exc:
        raise ValueError("ruta fuera del directorio destino") from exc

    return output


def iter_local_entries(path: Path):
    size = path.stat().st_size

    with path.open("rb") as fh:
        offset = 0
        index = 0

        if fh.read(4) == SPLIT_MARKER:
            offset = 4
        else:
            fh.seek(0)

        while offset + 30 <= size:
            fh.seek(offset)
            signature = fh.read(4)

            if signature != LOCAL_FILE_HEADER:
                next_offset = find_next_header(fh, offset + 1, size)
                if next_offset is None:
                    break
                offset = next_offset
                continue

            header = fh.read(26)
            if len(header) != 26:
                break

            (
                version_needed,
                flags,
                method,
                _mtime,
                _mdate,
                crc32,
                compressed_size,
                uncompressed_size,
                name_len,
                extra_len,
            ) = struct.unpack("<HHHHHIIIHH", header)

            del version_needed
            name_raw = fh.read(name_len)
            extra = fh.read(extra_len)
            if len(name_raw) != name_len or len(extra) != extra_len:
                break

            if compressed_size == 0xFFFFFFFF or uncompressed_size == 0xFFFFFFFF:
                compressed_size, uncompressed_size = parse_zip64_extra(
                    extra, compressed_size, uncompressed_size
                )

            has_data_descriptor = bool(flags & (1 << 3))
            name = decode_name(name_raw, flags)
            data_offset = fh.tell()
            is_dir = name.endswith("/")

            entry = Entry(
                index=index,
                header_offset=offset,
                data_offset=data_offset,
                name=name,
                method=method,
                flags=flags,
                crc32=None if has_data_descriptor else crc32,
                compressed_size=None if has_data_descriptor else compressed_size,
                uncompressed_size=None if has_data_descriptor else uncompressed_size,
                is_dir=is_dir,
            )

            yield entry
            index += 1

            if has_data_descriptor:
                next_offset = find_next_header(fh, data_offset, size)
                if next_offset is None:
                    break
                offset = next_offset
            else:
                next_offset = data_offset + compressed_size
                if next_offset > size:
                    break
                offset = next_offset


def find_next_header(fh, start: int, file_size: int) -> int | None:
    fh.seek(start)
    absolute = start
    tail = b""

    while absolute < file_size:
        chunk = fh.read(CHUNK_SIZE)
        if not chunk:
            return None

        data = tail + chunk
        found = data.find(LOCAL_FILE_HEADER)
        if found != -1:
            return absolute - len(tail) + found

        tail = data[-3:]
        absolute += len(chunk)

    return None


def extract_known_size(fh, entry: Entry, destination: Path, overwrite: bool) -> Entry:
    if entry.is_dir:
        safe_output_path(destination, entry.name).mkdir(parents=True, exist_ok=True)
        entry.extracted = True
        return entry

    if entry.compressed_size is None:
        entry.skipped_reason = "tamano comprimido desconocido; faltan metadatos"
        return entry

    end_offset = entry.data_offset + entry.compressed_size
    fh.seek(0, os.SEEK_END)
    file_size = fh.tell()
    if end_offset > file_size:
        entry.truncated = True
        entry.skipped_reason = "la entrada continua en otro volumen"
        return entry

    try:
        output_path = safe_output_path(destination, entry.name)
    except ValueError as exc:
        entry.skipped_reason = str(exc)
        return entry

    if output_path.exists() and not overwrite:
        entry.skipped_reason = "ya existe; usa --overwrite para reemplazar"
        return entry

    output_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = output_path.with_name(output_path.name + ".partial")

    crc = 0
    written = 0
    remaining = entry.compressed_size
    fh.seek(entry.data_offset)

    try:
        with tmp_path.open("wb") as out:
            if entry.method == 0:
                while remaining:
                    chunk = fh.read(min(CHUNK_SIZE, remaining))
                    if not chunk:
                        entry.truncated = True
                        break
                    remaining -= len(chunk)
                    crc = binascii.crc32(chunk, crc)
                    written += len(chunk)
                    out.write(chunk)

            elif entry.method == 8:
                decompressor = zlib.decompressobj(-zlib.MAX_WBITS)
                while remaining:
                    chunk = fh.read(min(CHUNK_SIZE, remaining))
                    if not chunk:
                        entry.truncated = True
                        break
                    remaining -= len(chunk)
                    data = decompressor.decompress(chunk)
                    if data:
                        crc = binascii.crc32(data, crc)
                        written += len(data)
                        out.write(data)

                data = decompressor.flush()
                if data:
                    crc = binascii.crc32(data, crc)
                    written += len(data)
                    out.write(data)

            else:
                entry.skipped_reason = f"metodo de compresion ZIP no soportado: {entry.method}"
                tmp_path.unlink(missing_ok=True)
                return entry

        if entry.truncated:
            tmp_path.unlink(missing_ok=True)
            entry.skipped_reason = "datos incompletos"
            return entry

        if entry.crc32 is not None and (crc & 0xFFFFFFFF) != entry.crc32:
            tmp_path.unlink(missing_ok=True)
            entry.skipped_reason = "CRC no coincide; datos corruptos o incompletos"
            return entry

        if entry.uncompressed_size is not None and written != entry.uncompressed_size:
            tmp_path.unlink(missing_ok=True)
            entry.skipped_reason = "tamano descomprimido no coincide"
            return entry

        tmp_path.replace(output_path)
        entry.extracted = True
        return entry

    except zlib.error as exc:
        tmp_path.unlink(missing_ok=True)
        entry.skipped_reason = f"error al descomprimir deflate: {exc}"
        return entry
    except OSError as exc:
        tmp_path.unlink(missing_ok=True)
        entry.skipped_reason = f"error de escritura: {exc}"
        return entry


def print_entry(entry: Entry) -> None:
    size = "?" if entry.uncompressed_size is None else str(entry.uncompressed_size)
    compressed = "?" if entry.compressed_size is None else str(entry.compressed_size)
    kind = "dir" if entry.is_dir else "file"
    print(
        f"{entry.index:05d} {kind:4s} method={entry.method:<2d} "
        f"usize={size:>10s} csize={compressed:>10s} offset={entry.header_offset:>10d} "
        f"{entry.name}"
    )


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Recupera entradas completas desde una parte ZIP .z01."
    )
    parser.add_argument("archivo", type=Path, help="Parte .z01 a escanear")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        help="Directorio destino. Por defecto: <archivo>_recuperado",
    )
    parser.add_argument("--list", action="store_true", help="Solo listar entradas detectadas")
    parser.add_argument("--overwrite", action="store_true", help="Sobrescribir ficheros existentes")
    args = parser.parse_args()

    if not args.archivo.exists():
        print(f"No existe: {args.archivo}", file=sys.stderr)
        return 2

    output = args.output or args.archivo.with_name(args.archivo.stem + "_recuperado")

    entries = list(iter_local_entries(args.archivo))
    if args.list:
        for entry in entries:
            print_entry(entry)
        print(f"\nEntradas detectadas: {len(entries)}")
        return 0

    output.mkdir(parents=True, exist_ok=True)
    extracted = 0
    skipped = 0

    with args.archivo.open("rb") as fh:
        for entry in entries:
            result = extract_known_size(fh, entry, output, args.overwrite)
            if result.extracted:
                extracted += 1
                print(f"OK   {result.name}")
            else:
                skipped += 1
                reason = result.skipped_reason or "no extraido"
                print(f"SKIP {result.name} ({reason})")

    print()
    print(f"Destino: {output}")
    print(f"Entradas detectadas: {len(entries)}")
    print(f"Extraidas: {extracted}")
    print(f"Omitidas: {skipped}")

    if skipped:
        print(
            "Nota: lo omitido puede depender de la parte .z02/.z03/... y del .zip final "
            "que contiene el indice central."
        )

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
