import io
import os
import stat
import sys
import tempfile
import types
import unittest
import gzip
import zipfile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from command_palette.addon_loader import load_addons
from command_palette.matcher import CommandMatcher
from addons.file_commands.handler import (
    _SizeEntry,
    _collect_size_entries,
    _compress_archive,
    _decompress_file,
    _show_sizes,
    _size_entry_sort_key,
)


class FileSizeCommandTests(unittest.TestCase):
    def test_size_sort_keys_keep_bytes_numeric_and_text_columns_alphabetical(self) -> None:
        root = Path("/tmp/directorio")
        entries = [
            _SizeEntry(root / "zeta.txt", "fichero", 10),
            _SizeEntry(root / "alfa", "carpeta", 2),
            _SizeEntry(root / "Beta.txt", "fichero", 100),
        ]

        by_size = sorted(entries, key=lambda entry: _size_entry_sort_key(entry, root, "size"))
        by_name = sorted(entries, key=lambda entry: _size_entry_sort_key(entry, root, "#0"))
        by_kind = sorted(entries, key=lambda entry: _size_entry_sort_key(entry, root, "kind"))

        self.assertEqual([entry.size_bytes for entry in by_size], [2, 10, 100])
        self.assertEqual([entry.path.name for entry in by_name], ["alfa", "Beta.txt", "zeta.txt"])
        self.assertEqual([entry.path.name for entry in by_kind], ["alfa", "zeta.txt", "Beta.txt"])

    def test_command_is_registered_and_extracts_directory(self) -> None:
        commands, errors = load_addons(Path(__file__).resolve().parents[1] / "addons")
        match = CommandMatcher(commands).search('ver tamaños "/tmp/una carpeta"', limit=1)[0]
        archive_match = CommandMatcher(commands).search('descomprimir archivo "/tmp/archivo.zip"', limit=1)[0]
        compress_match = CommandMatcher(commands).search('comprimir zip "/tmp/archivo.txt"', limit=1)[0]
        compress_format_only = CommandMatcher(commands).search("comprimir rar", limit=1)[0]
        compress_variant = CommandMatcher(commands).search('comprimir archivo "/tmp/archivo.txt" en zip', limit=1)[0]

        self.assertEqual(errors, [])
        self.assertEqual(match.command.definition.full_id, "file_commands.show_sizes")
        self.assertEqual(match.parameters, {"directorio": "/tmp/una carpeta"})
        self.assertEqual(archive_match.command.definition.full_id, "file_commands.decompress_rar")
        self.assertEqual(archive_match.parameters, {"archivo": "/tmp/archivo.zip"})
        self.assertEqual(compress_match.command.definition.full_id, "file_commands.compress_archive")
        self.assertEqual(
            compress_match.parameters,
            {"formato": "zip", "archivo": "/tmp/archivo.txt"},
        )
        self.assertEqual(compress_format_only.command.definition.full_id, "file_commands.compress_archive")
        self.assertEqual(compress_format_only.parameters, {"formato": "rar"})
        self.assertEqual(
            compress_variant.parameters,
            {"archivo": "/tmp/archivo.txt", "formato": "zip"},
        )

    def test_collects_files_and_recursive_folder_sizes(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir).resolve()
            nested = root / "documentos"
            nested.mkdir()
            (root / "uno.txt").write_bytes(b"12345")
            (nested / "dos.bin").write_bytes(b"1234567")

            def apparent_file_size(file_stat: os.stat_result) -> int:
                return file_stat.st_size if stat.S_ISREG(file_stat.st_mode) else 0

            with patch("addons.file_commands.handler._allocated_size", side_effect=apparent_file_size):
                entries, total, errors = _collect_size_entries(root)

            sizes = {
                entry.path.relative_to(root).as_posix() if entry.path != root else ".": entry.size_bytes
                for entry in entries
            }
            kinds = {
                entry.path.relative_to(root).as_posix() if entry.path != root else ".": entry.kind
                for entry in entries
            }

            self.assertEqual(errors, [])
            self.assertEqual(total, 12)
            self.assertEqual(sizes, {".": 12, "documentos": 7, "uno.txt": 5, "documentos/dos.bin": 7})
            self.assertEqual(kinds["."], "carpeta")
            self.assertEqual(kinds["documentos/dos.bin"], "fichero")

    def test_collects_size_entries_incrementally_when_callback_is_provided(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir).resolve()
            nested = root / "documentos"
            nested.mkdir()
            (root / "uno.txt").write_bytes(b"12345")
            (nested / "dos.bin").write_bytes(b"1234567")
            published = []

            with patch(
                "addons.file_commands.handler._allocated_size",
                side_effect=lambda file_stat: file_stat.st_size if stat.S_ISREG(file_stat.st_mode) else 0,
            ):
                entries, total, errors = _collect_size_entries(root, on_entry=published.append)

            published_paths = [item.path.relative_to(root).as_posix() if item.path != root else "." for item in published]
            self.assertEqual(errors, [])
            self.assertEqual(total, 12)
            self.assertEqual(len(entries), 4)
            self.assertEqual(published_paths[0], ".")
            self.assertIn("uno.txt", published_paths)
            self.assertIn("documentos/dos.bin", published_paths)
            self.assertGreaterEqual(published_paths.count("."), 2)

    def test_publishes_direct_children_before_descending_into_a_folder(self) -> None:
        class FakeDirectoryEntry:
            def __init__(self, path: Path) -> None:
                self.path = str(path)
                self._path = path

            def stat(self, *, follow_symlinks: bool = True) -> os.stat_result:
                return self._path.stat(follow_symlinks=follow_symlinks)

        class FakeScanner:
            def __init__(self, entries: list[FakeDirectoryEntry]) -> None:
                self._entries = entries

            def __enter__(self):
                return self

            def __exit__(self, _exc_type, _exc_value, _traceback) -> None:
                return None

            def __iter__(self):
                return iter(self._entries)

        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir).resolve()
            first_folder = root / "a_carpeta"
            first_folder.mkdir()
            nested_file = first_folder / "dentro.txt"
            nested_file.write_bytes(b"123")
            sibling_file = root / "z_hermano.txt"
            sibling_file.write_bytes(b"12345")
            children = {
                root: [first_folder, sibling_file],
                first_folder: [nested_file],
            }
            published = []

            def fake_scandir(path):
                directory = Path(path)
                return FakeScanner([FakeDirectoryEntry(child) for child in children[directory]])

            with (
                patch("addons.file_commands.handler.os.scandir", side_effect=fake_scandir),
                patch(
                    "addons.file_commands.handler._allocated_size",
                    side_effect=lambda file_stat: file_stat.st_size if stat.S_ISREG(file_stat.st_mode) else 0,
                ),
            ):
                _collect_size_entries(root, on_entry=published.append)

            published_paths = [
                item.path.relative_to(root).as_posix() if item.path != root else "."
                for item in published
            ]
            self.assertLess(published_paths.index("z_hermano.txt"), published_paths.index("a_carpeta/dentro.txt"))

    def test_show_sizes_reports_only_direct_entries(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            (root / "archivo.txt").write_bytes(b"contenido")
            nested = root / "documentos"
            nested.mkdir()
            (nested / "oculto.txt").write_bytes(b"interno")

            with patch(
                "addons.file_commands.handler._allocated_size",
                side_effect=lambda file_stat: file_stat.st_size if stat.S_ISREG(file_stat.st_mode) else 0,
            ):
                report = _show_sizes(str(root))

            self.assertIn("Tamaños en disco:", report)
            self.assertIn("Total: 16 B (16 bytes)", report)
            self.assertIn("Elementos directos: 1 fichero(s), 1 carpeta(s)", report)
            self.assertIn("CARPETA", report)
            self.assertIn("FICHERO", report)
            self.assertIn("archivo.txt", report)
            self.assertIn("documentos", report)
            self.assertNotIn("oculto.txt", report)

    def test_show_sizes_opens_a_window_when_command_has_a_root_window(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            parent = object()

            with patch("addons.file_commands.handler._SizeReportWindow") as report_window:
                result = _show_sizes(str(root), SimpleNamespace(root_window=parent))

            report_window.assert_called_once_with(parent, root.resolve())
            self.assertEqual(result, f"Ventana de tamaños abierta: {root.resolve()}")

    def test_show_sizes_rejects_a_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            file_path = Path(tmpdir) / "archivo.txt"
            file_path.write_text("contenido", encoding="utf-8")

            with self.assertRaises(NotADirectoryError):
                _show_sizes(str(file_path))

    def test_decompress_zip_creates_a_new_sibling_directory(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            archive = Path(tmpdir).resolve() / "paquete.zip"
            with zipfile.ZipFile(archive, "w") as zip_archive:
                zip_archive.writestr("documentos/saludo.txt", "hola ZIP")

            result = _decompress_file(str(archive))

            destination = archive.parent / "paquete"
            self.assertIn("Formato: ZIP", result)
            self.assertIn(f"Destino: {destination}", result)
            self.assertEqual((destination / "documentos" / "saludo.txt").read_text(encoding="utf-8"), "hola ZIP")

    def test_compress_zip_creates_archive_without_overwriting_existing_output(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            source = Path(tmpdir).resolve() / "proyecto"
            source.mkdir()
            (source / "saludo.txt").write_text("hola ZIP", encoding="utf-8")

            first_result = _compress_archive("zip", str(source))
            second_result = _compress_archive("zip", str(source))

            first_archive = source.parent / "proyecto.zip"
            second_archive = source.parent / "proyecto_2.zip"
            self.assertIn("Formato: ZIP", first_result)
            self.assertIn(f"Archivo comprimido: {first_archive}", first_result)
            self.assertIn(f"Archivo comprimido: {second_archive}", second_result)
            with zipfile.ZipFile(first_archive) as archive:
                self.assertEqual(archive.read("proyecto/saludo.txt"), b"hola ZIP")

    def test_compress_without_source_opens_a_file_selector(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            source = Path(tmpdir).resolve() / "saludo.txt"
            source.write_text("hola", encoding="utf-8")

            with patch(
                "addons.file_commands.handler.filedialog.askopenfilename",
                return_value=str(source),
            ):
                result = _compress_archive("zip")

            self.assertIn("Formato: ZIP", result)
            self.assertTrue((source.parent / "saludo.zip").exists())

    def test_compress_rar_uses_external_rar_command(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            source = Path(tmpdir).resolve() / "saludo.txt"
            source.write_text("hola", encoding="utf-8")
            destination = source.parent / "saludo.rar"

            def fake_run(*_args, **_kwargs):
                destination.write_bytes(b"fake RAR")
                return SimpleNamespace(returncode=0, stdout="", stderr="")

            with (
                patch("addons.file_commands.handler.shutil.which", side_effect=lambda name: "/usr/bin/rar" if name == "rar" else None),
                patch("addons.file_commands.handler.subprocess.run", side_effect=fake_run) as run,
            ):
                result = _compress_archive("rar", str(source))

            self.assertIn("Formato: RAR", result)
            run.assert_called_once()
            self.assertIn("-r", run.call_args.args[0])
            self.assertTrue(destination.exists())

    def test_compress_rejects_unknown_format(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            source = Path(tmpdir).resolve() / "saludo.txt"
            source.write_text("hola", encoding="utf-8")

            with self.assertRaisesRegex(ValueError, "ZIP o RAR"):
                _compress_archive("tar", str(source))

    def test_decompress_gzip_creates_the_uncompressed_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            archive = Path(tmpdir).resolve() / "saludo.txt.gz"
            with gzip.open(archive, "wb") as gzip_file:
                gzip_file.write(b"hola GZ")

            result = _decompress_file(str(archive))

            destination = archive.parent / "saludo.txt"
            self.assertIn("Formato: GZ", result)
            self.assertIn(f"Destino: {destination}", result)
            self.assertEqual(destination.read_bytes(), b"hola GZ")

    def test_decompress_unknown_file_type_is_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            archive = Path(tmpdir) / "not-an-archive.txt"
            archive.write_text("texto", encoding="utf-8")

            with self.assertRaisesRegex(ValueError, "No se reconoce"):
                _decompress_file(str(archive))

    def test_decompress_rar_creates_a_new_sibling_directory(self) -> None:
        class FakeMember:
            def __init__(self, filename: str, content: bytes = b"", directory: bool = False) -> None:
                self.filename = filename
                self.content = content
                self.directory = directory

            def is_dir(self) -> bool:
                return self.directory

        members = [
            FakeMember("documentos/saludo.txt", b"hola RAR"),
            FakeMember("documentos", directory=True),
        ]

        class FakeRarFile:
            def __init__(self, path: str) -> None:
                self.path = path

            def __enter__(self):
                return self

            def __exit__(self, _exc_type, _exc_value, _traceback) -> None:
                return None

            def infolist(self):
                return members

            def open(self, member):
                return io.BytesIO(member.content)

        fake_rarfile = types.ModuleType("rarfile")
        fake_rarfile.RarFile = FakeRarFile

        with tempfile.TemporaryDirectory() as tmpdir:
            archive = Path(tmpdir).resolve() / "paquete.rar"
            archive.write_bytes(b"fake RAR")
            with patch.dict(sys.modules, {"rarfile": fake_rarfile}):
                result = _decompress_file(str(archive))

            destination = archive.parent / "paquete"
            self.assertIn(f"Destino: {destination}", result)
            self.assertEqual((destination / "documentos" / "saludo.txt").read_bytes(), b"hola RAR")

    def test_decompress_rar_rejects_path_traversal(self) -> None:
        class FakeMember:
            filename = "../fuera.txt"

            def is_dir(self) -> bool:
                return False

        class FakeRarFile:
            def __init__(self, _path: str) -> None:
                pass

            def __enter__(self):
                return self

            def __exit__(self, _exc_type, _exc_value, _traceback) -> None:
                return None

            def infolist(self):
                return [FakeMember()]

        fake_rarfile = types.ModuleType("rarfile")
        fake_rarfile.RarFile = FakeRarFile

        with tempfile.TemporaryDirectory() as tmpdir:
            archive = Path(tmpdir).resolve() / "malicioso.rar"
            archive.write_bytes(b"fake RAR")
            with patch.dict(sys.modules, {"rarfile": fake_rarfile}):
                with self.assertRaises(ValueError):
                    _decompress_file(str(archive))

            self.assertFalse((archive.parent / "malicioso").exists())


if __name__ == "__main__":
    unittest.main()
