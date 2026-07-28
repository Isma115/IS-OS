import os
from pathlib import Path
import tempfile
import time
import unittest

from addons.global_python_scripts.sistema.limpiar_temporales import (
    CleanupRoot,
    delete_cleanup_path,
    is_safe_cleanup_path,
    scan_cleanup_candidates,
)


class TemporaryCleanerTests(unittest.TestCase):
    def test_scans_old_cache_entries_and_old_files_without_touching_recent_ones(self) -> None:
        now = time.time()
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            cache_root = root / "cache"
            cache_root.mkdir()
            old_cache = cache_root / "aplicacion"
            old_cache.mkdir()
            (old_cache / "datos.bin").write_bytes(b"cache")
            recent_cache = cache_root / "reciente.tmp"
            recent_cache.write_bytes(b"new")
            old_files_root = root / "descargas"
            old_files_root.mkdir()
            old_file = old_files_root / "informe_antiguo.txt"
            old_file.write_text("archivo", encoding="utf-8")
            recent_file = old_files_root / "informe_reciente.txt"
            recent_file.write_text("archivo", encoding="utf-8")

            old_time = now - 120 * 86400
            recent_time = now - 2 * 86400
            for path in (old_cache, old_cache / "datos.bin", old_file):
                os.utime(path, (old_time, old_time))
            for path in (recent_cache, recent_file):
                os.utime(path, (recent_time, recent_time))

            result = scan_cleanup_candidates(
                (CleanupRoot(cache_root, "Caché", "Caché de prueba"),),
                old_files_root,
                cache_age_days=7,
                old_files_age_days=90,
                now=now,
            )

            paths = {candidate.path for candidate in result.candidates}
            self.assertIn(old_cache.resolve(), paths)
            self.assertIn(old_file.resolve(), paths)
            self.assertNotIn(recent_cache.resolve(), paths)
            self.assertNotIn(recent_file.resolve(), paths)
            self.assertTrue(old_cache.exists())
            self.assertTrue(old_file.exists())

    def test_safe_cleanup_paths_must_be_children_of_scanned_roots(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir).resolve()
            child = root / "candidato.tmp"
            child.write_text("contenido", encoding="utf-8")
            outside = root.parent / "fuera.tmp"

            self.assertTrue(is_safe_cleanup_path(child, (root,)))
            self.assertFalse(is_safe_cleanup_path(root, (root,)))
            self.assertFalse(is_safe_cleanup_path(outside, (root,)))
            with self.assertRaises(ValueError):
                delete_cleanup_path(outside, (root,))
            self.assertTrue(child.exists())


if __name__ == "__main__":
    unittest.main()
