import datetime as dt
from pathlib import Path
import tempfile
import unittest

from addons.global_python_scripts.sistema.capturar_pantalla import (
    build_capture_destination,
    default_capture_directory,
    suggested_capture_name,
)


class ScreenCaptureScriptTests(unittest.TestCase):
    def test_default_directory_prefers_pictures_then_desktop(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            home = Path(temporary_directory)
            (home / "Desktop").mkdir()
            self.assertEqual(default_capture_directory(home), (home / "Desktop").resolve())
            (home / "Pictures").mkdir()
            self.assertEqual(default_capture_directory(home), (home / "Pictures").resolve())

    def test_destination_is_png_and_does_not_overwrite_existing_files(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            directory = Path(temporary_directory)
            first = build_capture_destination(directory, "informe")
            first.write_bytes(b"primera")
            second = build_capture_destination(directory, "informe.png")

            self.assertEqual(first.name, "informe.png")
            self.assertEqual(second.name, "informe_2.png")

    def test_invalid_names_cannot_escape_destination_folder(self) -> None:
        with tempfile.TemporaryDirectory() as temporary_directory:
            directory = Path(temporary_directory)

            with self.assertRaises(ValueError):
                build_capture_destination(directory, "../fuera")
            with self.assertRaises(ValueError):
                build_capture_destination(directory, "foto.jpg")
            self.assertEqual(
                suggested_capture_name(dt.datetime(2026, 7, 26, 10, 30, 5)),
                "captura_2026-07-26_10-30-05.png",
            )


if __name__ == "__main__":
    unittest.main()
