from pathlib import Path
import tempfile
import unittest

from addons.global_python_scripts.sistema.visor_de_archivos import scan_file_entries


class FileViewerScanTests(unittest.TestCase):
    def test_lists_direct_children_without_hidden_files_by_default(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            folder = root / "Carpeta"
            folder.mkdir()
            visible_file = root / "documento.txt"
            visible_file.write_text("contenido", encoding="utf-8")
            (root / ".oculto.txt").write_text("oculto", encoding="utf-8")

            result = scan_file_entries(root)

            entries = {entry.name: entry for entry in result.entries}
            self.assertEqual(set(entries), {"Carpeta", "documento.txt"})
            self.assertTrue(entries["Carpeta"].is_directory)
            self.assertIsNone(entries["Carpeta"].size_bytes)
            self.assertEqual(entries["documento.txt"].size_bytes, len("contenido"))

    def test_recursive_search_is_accent_insensitive_and_reports_relative_path(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            nested = root / "Informes" / "2026"
            nested.mkdir(parents=True)
            target = nested / "Árbol final.txt"
            target.write_text("ok", encoding="utf-8")
            (root / "otro.txt").write_text("no", encoding="utf-8")

            result = scan_file_entries(root, query="arbol final", recursive=True)

            self.assertEqual([entry.path for entry in result.entries], [target.resolve()])
            self.assertEqual(result.entries[0].relative_path, "Informes/2026/Árbol final.txt")
            self.assertGreaterEqual(result.scanned_directories, 3)

    def test_result_limit_and_hidden_option_are_respected(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            root = Path(temporary_directory)
            (root / "uno.txt").write_text("1", encoding="utf-8")
            (root / "dos.txt").write_text("2", encoding="utf-8")
            (root / ".visible_si_se_pide.txt").write_text("3", encoding="utf-8")

            limited = scan_file_entries(root, max_results=1)
            with_hidden = scan_file_entries(root, show_hidden=True)

            self.assertEqual(len(limited.entries), 1)
            self.assertTrue(limited.limited)
            self.assertIn(".visible_si_se_pide.txt", {entry.name for entry in with_hidden.entries})


if __name__ == "__main__":
    unittest.main()
