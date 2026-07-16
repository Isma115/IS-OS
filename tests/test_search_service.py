from pathlib import Path
import tempfile
import unittest

from command_palette.search_service import SearchService


class SearchServiceTest(unittest.TestCase):
    def test_addon_dirs_returns_only_sorted_directories(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            (root / "zeta").mkdir()
            (root / "alpha").mkdir()
            (root / "notes.txt").write_text("skip", encoding="utf-8")
            service = SearchService(app_root=Path.cwd())
            try:
                self.assertEqual([path.name for path in service.addon_dirs(root)], ["alpha", "zeta"])
            finally:
                service.close()

    def test_scan_directory_returns_entries_with_relative_paths(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            reports = root / "reportes"
            reports.mkdir()
            target = reports / "resumen.txt"
            target.write_text("ok", encoding="utf-8")
            (root / ".hidden.txt").write_text("hidden", encoding="utf-8")
            service = SearchService(app_root=Path.cwd())
            try:
                entries = service.scan_directory(root, max_depth=2, max_entries=20, include_hidden=False)
            finally:
                service.close()

            by_relative_path = {entry.relative_path: entry for entry in entries}
            self.assertEqual(by_relative_path["reportes"].kind, "directory")
            self.assertEqual(by_relative_path["reportes/resumen.txt"].kind, "file")
            self.assertEqual(by_relative_path["reportes/resumen.txt"].path, str(target))
            self.assertNotIn(".hidden.txt", by_relative_path)


if __name__ == "__main__":
    unittest.main()
