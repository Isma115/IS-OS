from __future__ import annotations

import json
from pathlib import Path
import tempfile
import unittest

from command_palette.script_availability import ScriptAvailabilityError, ScriptAvailabilityStore


class ScriptAvailabilityStoreTests(unittest.TestCase):
    def test_profiles_can_be_saved_loaded_activated_and_deleted(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "script_availability.json"
            store = ScriptAvailabilityStore(path)

            saved = store.save_profile(
                "Producción",
                {"excel/herramienta.py": True, "consultas/otra.py": False},
                description="Herramientas de producción",
                activate=True,
            )
            store.save_profile("Solo consultas", {"consultas/otra.py": True})

            self.assertEqual(saved.name, "Producción")
            self.assertEqual(store.active_profile_name(), "Producción")
            self.assertEqual(store.enabled_scripts(), ("excel/herramienta.py",))
            self.assertEqual(store.get("producción").description, "Herramientas de producción")

            store.set_active("Solo consultas")
            self.assertEqual(store.enabled_scripts(), ("consultas/otra.py",))
            self.assertTrue(store.delete("Solo consultas"))
            self.assertEqual(store.active_profile_name(), "Producción")

    def test_invalid_paths_and_duplicate_profiles_are_rejected(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            store = ScriptAvailabilityStore(Path(directory) / "script_availability.json")

            with self.assertRaises(ScriptAvailabilityError):
                store.save_profile("perfil", {"../fuera.py": True})

            store.save_profile("perfil", {"excel/herramienta.py": True}, activate=True)
            path = Path(directory) / "script_availability.json"
            data = json.loads(path.read_text(encoding="utf-8"))
            data["profiles"].append(data["profiles"][0])
            path.write_text(json.dumps(data), encoding="utf-8")

            with self.assertRaises(ScriptAvailabilityError):
                store.list_profiles()


if __name__ == "__main__":
    unittest.main()
