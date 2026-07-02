from pathlib import Path
import tempfile
import unittest

from command_palette.addon_loader import load_addons
from command_palette.applications import ApplicationCandidate, ApplicationIndex
from command_palette.favorites import FavoritePathStore
from command_palette.matcher import CommandMatcher
from command_palette.models import ExecutionContext
from command_palette.ui import SuggestionRow, _format_suggestion_row_text, _path_kind_from_query
from addons.application_commands.handler import (
    _resolve_application,
    _resolve_running_application,
    suggest as suggest_applications,
)


class CommandMatcherTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.commands, cls.errors = load_addons(Path("addons"))
        cls.matcher = CommandMatcher(cls.commands)

    def test_addons_load(self):
        self.assertEqual(self.errors, [])
        self.assertEqual(len(self.commands), 8)

    def test_application_command_loads_suggester(self):
        command = next(item for item in self.commands if item.definition.full_id == "application_commands.open_application")
        self.assertIsNotNone(command.suggester)

    def test_read_file_match_extracts_parameter(self):
        result = self.matcher.search("leer archivo README.md", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "file_commands.read_file")
        self.assertEqual(result.parameters, {"archivo": "README.md"})

    def test_accented_application_match_extracts_parameter(self):
        result = self.matcher.search("abrir aplicación Safari", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "application_commands.open_application")
        self.assertEqual(result.parameters, {"aplicacion": "Safari"})

    def test_close_application_match_extracts_parameter(self):
        result = self.matcher.search("cerrar app Safari", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "application_commands.close_application")
        self.assertEqual(result.parameters, {"aplicacion": "Safari"})

    def test_directory_synonym_match_extracts_parameter(self):
        result = self.matcher.search("abre carpeta .", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "file_commands.open_directory")
        self.assertEqual(result.parameters, {"directorio": "."})

    def test_suggestion_text_uses_matched_command_variant(self):
        result = self.matcher.search("abre carpeta .", limit=1)[0]
        row = SuggestionRow(result, result.parameters, result.score)
        text = _format_suggestion_row_text(row)
        self.assertTrue(text.startswith("Abre carpeta"))
        self.assertNotIn("Abrir directorio", text)

    def test_favorite_add_command_extracts_path_and_alias(self):
        result = self.matcher.search("guardar ruta /tmp como temporales, tmp", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "favorite_paths.add_favorite_path")
        self.assertEqual(result.parameters, {"ruta": "/tmp", "alias": "temporales, tmp"})

    def test_favorite_add_command_matches_without_parameters(self):
        result = self.matcher.search("añadir ruta", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "favorite_paths.add_favorite_path")
        self.assertEqual(result.parameters, {})


class FavoritePathStoreTest(unittest.TestCase):
    def test_add_match_and_delete_favorite_path(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            storage = Path(tmpdir) / "favorite_paths.json"
            target = Path(tmpdir) / "reportes"
            target.mkdir()

            store = FavoritePathStore(storage)
            favorite = store.add(target, ["reportes", "informes"], kind="directory")

            match = store.best_match("info", kind="directory")
            self.assertIsNotNone(match)
            self.assertEqual(match.favorite.id, favorite.id)

            self.assertTrue(store.delete("reportes"))
            self.assertEqual(store.list(), [])

    def test_path_selector_kind_asks_when_route_type_is_generic(self):
        self.assertEqual(_path_kind_from_query("añadir ruta"), "any")
        self.assertEqual(_path_kind_from_query("añadir archivo preferido"), "file")
        self.assertEqual(_path_kind_from_query("añadir fichero preferido"), "file")
        self.assertEqual(_path_kind_from_query("añadir directorio preferido"), "directory")
        self.assertEqual(_path_kind_from_query("añadir carpeta preferida"), "directory")


class ApplicationSuggestionTest(unittest.TestCase):
    def test_application_index_matches_partial_name(self):
        index = ApplicationIndex()
        index._loaded = True
        index._applications = [
            ApplicationCandidate("Safari", "/Applications/Safari.app", ("Safari",)),
            ApplicationCandidate("Visual Studio Code", "/Applications/Visual Studio Code.app", ("Visual Studio Code", "VSCode")),
        ]

        match = index.best_match("saf")
        self.assertIsNotNone(match)
        self.assertEqual(match.application.name, "Safari")

    def test_application_addon_suggests_and_resolves_with_context_index(self):
        index = ApplicationIndex()
        index._loaded = True
        index._applications = [
            ApplicationCandidate("Safari", "/Applications/Safari.app", ("Safari",)),
        ]
        context = ExecutionContext(app_root=Path.cwd(), addon_dir=Path.cwd(), application_index=index)

        suggestions = suggest_applications("open_application", {"aplicacion": "saf"}, "abrir app saf", context)
        self.assertEqual(suggestions[0].value, "/Applications/Safari.app")
        self.assertEqual(_resolve_application("saf", context), "/Applications/Safari.app")

    def test_close_application_addon_uses_running_application_index(self):
        running_index = ApplicationIndex()
        running_index._loaded = True
        running_index._applications = [
            ApplicationCandidate("Safari", "/Applications/Safari.app", ("Safari",)),
        ]
        context = ExecutionContext(app_root=Path.cwd(), addon_dir=Path.cwd(), running_application_index=running_index)

        suggestions = suggest_applications("close_application", {"aplicacion": "saf"}, "cerrar app saf", context)
        self.assertEqual(suggestions[0].value, "/Applications/Safari.app")
        self.assertEqual(_resolve_running_application("saf", context), "/Applications/Safari.app")


if __name__ == "__main__":
    unittest.main()
