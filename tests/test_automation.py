from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from command_palette.automation import AutomationError, AutomationStore, automation_from_values, step_summary


class AutomationStoreTests(unittest.TestCase):
    def test_save_get_and_delete_automation(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            store = AutomationStore(Path(directory) / "automations.json")
            saved = store.save(
                automation_from_values(
                    "abrir_google",
                    "Abre una búsqueda",
                    "2",
                    [{"type": "command", "command_id": "web_commands.search_google", "parameters": {"busqueda": "IS-OS"}}],
                )
            )

            self.assertEqual(saved.name, "abrir_google")
            self.assertEqual(store.get("ABRIR_GOOGLE").description, "Abre una búsqueda")
            self.assertTrue(store.delete("abrir_google"))
            self.assertIsNone(store.get("abrir_google"))

    def test_keyboard_shortcut_and_summary_are_normalized(self) -> None:
        automation = automation_from_values(
            "atajo",
            "",
            0,
            [{"type": "key", "keys": "cmd, space"}],
        )

        self.assertEqual(automation.steps[0]["keys"], ["cmd", "space"])
        self.assertEqual(step_summary(automation.steps[0]), "cmd + space")

    def test_image_click_action_is_normalized(self) -> None:
        automation = automation_from_values(
            "click_imagen",
            "",
            0,
            [{"type": "image_click", "image_id": "boton-guardar", "confidence": "0.88", "button": "left", "clicks": "2"}],
        )

        self.assertEqual(
            automation.steps[0],
            {"type": "image_click", "image_id": "boton-guardar", "confidence": 0.88, "button": "left", "clicks": 2},
        )

    def test_invalid_name_and_empty_steps_are_rejected(self) -> None:
        with self.assertRaises(AutomationError):
            automation_from_values("nombre con espacios", "", 0, [{"type": "wait", "seconds": 0}])
        with self.assertRaises(AutomationError):
            automation_from_values("vacio", "", 0, [])
