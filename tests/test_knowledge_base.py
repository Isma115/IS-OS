from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

from command_palette.knowledge_base import KnowledgeBaseError, KnowledgeImageStore


class KnowledgeImageStoreTests(unittest.TestCase):
    def test_save_capture_records_name_filename_and_region(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory) / "knowledge_base"
            source = Path(directory) / "capture.png"
            source.write_bytes(b"fake-png")

            item = KnowledgeImageStore(root).save_capture(source, "Mapa parcela Norte", (10, 20, 300, 200))

            self.assertEqual(item["name"], "Mapa parcela Norte")
            self.assertEqual(item["filename"], "images/mapa-parcela-norte.png")
            self.assertEqual(item["region"], {"x": 10, "y": 20, "width": 300, "height": 200})
            self.assertTrue((root / item["filename"]).exists())
            self.assertEqual(json.loads((root / "images.json").read_text(encoding="utf-8"))["images"][0]["id"], "mapa-parcela-norte")

    def test_same_display_name_does_not_overwrite_previous_capture(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory) / "knowledge_base"
            source = Path(directory) / "capture.png"
            source.write_bytes(b"fake-png")
            store = KnowledgeImageStore(root)

            first = store.save_capture(source, "Panel", (0, 0, 10, 10))
            second = store.save_capture(source, "Panel", (0, 0, 10, 10))

            self.assertEqual(first["filename"], "images/panel.png")
            self.assertEqual(second["filename"], "images/panel-2.png")

    def test_empty_name_is_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "capture.png"
            source.write_bytes(b"fake-png")
            with self.assertRaises(KnowledgeBaseError):
                KnowledgeImageStore(Path(directory) / "knowledge_base").save_capture(source, " ", (0, 0, 10, 10))
