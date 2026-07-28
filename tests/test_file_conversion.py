import json
from pathlib import Path
import tempfile
import unittest

from command_palette.addon_loader import load_addons
from command_palette.matcher import CommandMatcher
from addons.file_conversion.handler import _convert_file


class FileConversionTests(unittest.TestCase):
    def test_command_is_registered_with_all_conversion_parameters(self) -> None:
        commands, errors = load_addons(Path(__file__).resolve().parents[1] / "addons")
        match = CommandMatcher(commands).search('convierte "/tmp/foto original.png" de png a webp', limit=1)[0]

        self.assertEqual(errors, [])
        self.assertEqual(match.command.definition.full_id, "file_conversion.convert_file")
        self.assertEqual(
            match.parameters,
            {
                "archivo": "/tmp/foto original.png",
                "formato_origen": "png",
                "formato_destino": "webp",
            },
        )

    def test_converts_text_to_json_in_a_new_sibling_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            source = Path(tmpdir) / "notas.txt"
            source.write_text("Línea uno\nLínea dos", encoding="utf-8")

            result = _convert_file(str(source), "texto", "json")

            destination = (Path(tmpdir) / "notas_convertido.json").resolve()
            self.assertTrue(destination.exists())
            self.assertEqual(json.loads(destination.read_text(encoding="utf-8")), {"texto": "Línea uno\nLínea dos"})
            self.assertEqual(source.read_text(encoding="utf-8"), "Línea uno\nLínea dos")
            self.assertIn(f"Destino: {destination}", result)

    def test_converts_csv_to_json_as_records(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            source = Path(tmpdir) / "datos.csv"
            source.write_text("nombre,edad\nAna,30\nLuis,28\n", encoding="utf-8")

            _convert_file(str(source), "csv", "json")

            destination = Path(tmpdir) / "datos_convertido.json"
            self.assertEqual(
                json.loads(destination.read_text(encoding="utf-8")),
                [{"nombre": "Ana", "edad": "30"}, {"nombre": "Luis", "edad": "28"}],
            )

    def test_converts_png_to_jpg(self) -> None:
        try:
            from PIL import Image
        except ModuleNotFoundError:
            self.skipTest("Pillow no está instalado")

        with tempfile.TemporaryDirectory() as tmpdir:
            source = Path(tmpdir) / "imagen.png"
            Image.new("RGBA", (4, 4), (255, 0, 0, 128)).save(source)

            _convert_file(str(source), "png", "jpg")

            destination = Path(tmpdir) / "imagen_convertido.jpg"
            self.assertTrue(destination.exists())
            with Image.open(destination) as image:
                self.assertEqual(image.format, "JPEG")
                self.assertEqual(image.mode, "RGB")

    def test_rejects_a_source_format_that_does_not_match_the_file(self) -> None:
        with tempfile.TemporaryDirectory() as tmpdir:
            source = Path(tmpdir) / "notas.txt"
            source.write_text("contenido", encoding="utf-8")

            with self.assertRaisesRegex(ValueError, "no coincide"):
                _convert_file(str(source), "pdf", "txt")


if __name__ == "__main__":
    unittest.main()
