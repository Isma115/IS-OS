import queue
from pathlib import Path
import threading
import tempfile
import unittest
from unittest.mock import patch

from command_palette.addon_loader import load_addons
from command_palette.applications import ApplicationCandidate, ApplicationIndex
from command_palette.favorites import FavoritePathStore
from command_palette.history import CommandHistoryStore
from command_palette.matcher import CommandMatcher
from command_palette.models import CommandDefinition, CommandMatch, ExecutionContext, LoadedCommand, ParameterDefinition
from command_palette.search_service import DirectoryEntry
from command_palette.ui import (
    FloatingCommandWindow,
    SuggestionSearchResult,
    SuggestionRow,
    _format_suggestion_row_text,
    _path_kind_from_query,
    _query_from_suggestion_row,
)
from addons.application_commands.handler import (
    _resolve_application,
    _resolve_running_application,
    suggest as suggest_applications,
)
from addons.file_commands.handler import suggest as suggest_files


class CommandMatcherTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.commands, cls.errors = load_addons(Path("addons"))
        cls.matcher = CommandMatcher(cls.commands)

    def test_addons_load(self):
        self.assertEqual(self.errors, [])
        self.assertEqual(len(self.commands), 33)

    def test_execution_diagnostics_match(self):
        result = self.matcher.search("diagnostico ejecucion", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "system_monitor.execution_diagnostics")
        self.assertEqual(result.parameters, {})

    def test_automation_commands_match(self):
        self.assertEqual(
            self.matcher.search("venauto", limit=1)[0].command.definition.full_id,
            "automation_commands.open_automations",
        )
        result = self.matcher.search("auto ejemplo_busqueda_is_os", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "automation_commands.run_automation")
        self.assertEqual(result.parameters, {"automatismo": "ejemplo_busqueda_is_os"})

    def test_script_availability_command_matches(self):
        result = self.matcher.search("scripts disponibles", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "script_availability.open_script_availability")

    def test_knowledge_capture_command_match(self):
        self.assertEqual(
            self.matcher.search("capturar imagen", limit=1)[0].command.definition.full_id,
            "knowledge_commands.capture_knowledge_image",
        )

    def test_create_txt_match(self):
        result = self.matcher.search("crear txt", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "file_commands.create_txt")
        self.assertEqual(result.parameters, {})

    def test_convert_file_match_extracts_source_and_target_formats(self):
        result = self.matcher.search('convertir "foto de verano.png" de png a jpg', limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "file_conversion.convert_file")
        self.assertEqual(
            result.parameters,
            {"archivo": "foto de verano.png", "formato_origen": "png", "formato_destino": "jpg"},
        )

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

    def test_short_app_command_extracts_parameter(self):
        result = self.matcher.search("app Safari", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "application_commands.open_application")
        self.assertEqual(result.parameters, {"aplicacion": "Safari"})

    def test_close_application_match_extracts_parameter(self):
        result = self.matcher.search("cerrar app Safari", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "application_commands.close_application")
        self.assertEqual(result.parameters, {"aplicacion": "Safari"})

    def test_lock_screen_match(self):
        result = self.matcher.search("bloquea pantalla", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "system_commands.lock_screen")
        self.assertEqual(result.parameters, {})

    def test_google_search_match_extracts_query(self):
        result = self.matcher.search("buscar google python tkinter", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "web_commands.search_google")
        self.assertEqual(result.parameters, {"busqueda": "python tkinter"})

    def test_youtube_search_match_extracts_query(self):
        result = self.matcher.search("buscar youtube python tkinter", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "web_commands.search_youtube")
        self.assertEqual(result.parameters, {"busqueda": "python tkinter"})

    def test_open_url_match_extracts_url(self):
        result = self.matcher.search("abrir url example.com", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "web_commands.open_url")
        self.assertEqual(result.parameters, {"url": "example.com"})

    def test_clipboard_copy_path_match_extracts_parameter(self):
        result = self.matcher.search("copiar ruta README.md", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "clipboard_commands.copy_path")
        self.assertEqual(result.parameters, {"ruta": "README.md"})

    def test_clipboard_read_match(self):
        result = self.matcher.search("leer portapapeles", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "clipboard_commands.read_clipboard")
        self.assertEqual(result.parameters, {})

    def test_find_file_match_extracts_query(self):
        result = self.matcher.search("buscar archivo resumen enero", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "file_commands.find_file")
        self.assertEqual(result.parameters, {"archivo": "resumen enero"})

    def test_empty_trash_match(self):
        result = self.matcher.search("vaciar papelera", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "system_commands.empty_trash")
        self.assertEqual(result.parameters, {})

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

    def test_suggestion_query_includes_all_parameters(self):
        result = self.matcher.search("buscar google python tkinter", limit=1)[0]
        row = SuggestionRow(result, result.parameters, result.score)

        self.assertEqual(_query_from_suggestion_row(row), 'buscar google "python tkinter"')

    def test_favorite_add_command_extracts_path_and_alias(self):
        result = self.matcher.search("guardar ruta /tmp como temporales, tmp", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "favorite_paths.add_favorite_path")
        self.assertEqual(result.parameters, {"ruta": "/tmp", "alias": "temporales, tmp"})

    def test_favorite_add_command_matches_without_parameters(self):
        result = self.matcher.search("añadir ruta", limit=1)[0]
        self.assertEqual(result.command.definition.full_id, "favorite_paths.add_favorite_path")
        self.assertEqual(result.parameters, {})


class FavoritePathStoreTest(unittest.TestCase):
    def test_ensure_standard_directories_adds_existing_user_folders(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            home = Path(tmpdir)
            for name in ("Downloads", "Documents", "Desktop", "Pictures", "Music"):
                (home / name).mkdir()
            storage = home / "favorites.json"
            store = FavoritePathStore(storage)

            added = store.ensure_standard_directories(home)

            self.assertEqual({item.name for item in added}, {"Downloads", "Documents", "Desktop", "Pictures", "Music"})
            self.assertEqual(len(store.list()), 5)
            self.assertEqual(len(store.ensure_standard_directories(home)), 0)
            self.assertEqual(
                store.best_match("descargas", kind="directory").path,
                str((home / "Downloads").resolve()),
            )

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

    def test_directory_favorite_matches_files_inside_it(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            storage = Path(tmpdir) / "favorite_paths.json"
            root = Path(tmpdir) / "proyecto"
            reports = root / "reportes"
            reports.mkdir(parents=True)
            target = reports / "resumen_enero.txt"
            target.write_text("ok", encoding="utf-8")

            store = FavoritePathStore(storage)
            store.add(root, ["proyecto"], kind="directory")

            by_name = store.best_referenced_path("enero", kind="file")
            self.assertIsNotNone(by_name)
            self.assertEqual(by_name.path, str(target.resolve()))

            by_relative_path = store.best_referenced_path("reportes/resumen", kind="file")
            self.assertIsNotNone(by_relative_path)
            self.assertEqual(by_relative_path.path, str(target.resolve()))

    def test_directory_favorite_matches_directories_inside_it(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            storage = Path(tmpdir) / "favorite_paths.json"
            root = Path(tmpdir) / "proyecto"
            target = root / "documentacion"
            target.mkdir(parents=True)

            store = FavoritePathStore(storage)
            store.add(root, ["proyecto"], kind="directory")

            match = store.best_referenced_path("document", kind="directory")
            self.assertIsNotNone(match)
            self.assertEqual(match.path, str(target.resolve()))

    def test_directory_scan_is_reused_while_typing(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            storage = Path(tmpdir) / "favorite_paths.json"
            root = Path(tmpdir) / "proyecto"
            root.mkdir()
            target = root / "resumen.txt"
            target.write_text("ok", encoding="utf-8")

            store = FavoritePathStore(storage)
            store.add(root, ["proyecto"])
            entry = DirectoryEntry(str(target), target.name, target.name, "file")

            with patch("command_palette.favorites.get_search_service") as factory:
                factory.return_value.scan_directory.return_value = [entry]

                first = store.match_referenced_paths("resumen", kind="file")
                second = store.match_referenced_paths("resumen", kind="file")

            self.assertEqual(first[0].path, second[0].path)
            factory.return_value.scan_directory.assert_called_once()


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

    def test_application_command_does_not_suggest_favorite_files_or_directories(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            storage = Path(tmpdir) / "favorite_paths.json"
            root = Path(tmpdir) / "Programita 2"
            root.mkdir()
            script = root / "main.py"
            script.write_text("print('ok')", encoding="utf-8")
            notes = root / "notes.txt"
            notes.write_text("ok", encoding="utf-8")

            store = FavoritePathStore(storage)
            store.add(root, ["Programita 2", "programita2"], kind="directory")
            context = ExecutionContext(
                app_root=Path.cwd(),
                addon_dir=Path.cwd(),
                favorite_paths=store,
            )

            python_suggestions = suggest_applications(
                "open_application",
                {"aplicacion": "programita2/main"},
                "abrir aplicación programita2/main",
                context,
            )
            self.assertEqual(python_suggestions[0].value, str(script.resolve()))
            self.assertEqual(
                suggest_applications(
                    "open_application",
                    {"aplicacion": "programita2/notes"},
                    "abrir aplicación programita2/notes",
                    context,
                ),
                [],
            )
            self.assertEqual(
                suggest_applications(
                    "open_application",
                    {"aplicacion": str(root)},
                    f"abrir aplicación {root}",
                    context,
                ),
                [],
            )
            self.assertEqual(
                suggest_applications(
                    "open_application",
                    {"aplicacion": str(notes)},
                    f"abrir aplicación {notes}",
                    context,
                ),
                [],
            )
            self.assertEqual(_resolve_application("programita2/main.py", context), str(script.resolve()))

    def test_open_application_executes_python_files(self):
        from command_palette.platform_actions import open_application

        with tempfile.TemporaryDirectory() as tmpdir:
            script = Path(tmpdir) / "main.py"
            script.write_text("print('ok')", encoding="utf-8")
            with patch("command_palette.platform_actions.run_python_file") as run_python:
                open_application(str(script))

            run_python.assert_called_once_with(script)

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


class FileSuggestionTest(unittest.TestCase):
    def test_find_file_addon_suggests_from_favorite_paths(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            storage = Path(tmpdir) / "favorite_paths.json"
            root = Path(tmpdir) / "proyecto"
            root.mkdir()
            target = root / "resumen_enero.txt"
            target.write_text("ok", encoding="utf-8")

            store = FavoritePathStore(storage)
            store.add(root, ["proyecto"], kind="directory")
            context = ExecutionContext(app_root=Path.cwd(), addon_dir=Path.cwd(), favorite_paths=store)

            suggestions = suggest_files("find_file", {"archivo": "enero"}, "buscar archivo enero", context)

            self.assertEqual(suggestions[0].value, str(target.resolve()))


class DeferredEnterExecutionTest(unittest.TestCase):
    def test_suggestion_row_infers_path_from_favorite_directory(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            storage = Path(tmpdir) / "favorite_paths.json"
            root = Path(tmpdir) / "proyecto"
            root.mkdir()
            target = root / "resumen_enero.txt"
            target.write_text("ok", encoding="utf-8")

            store = FavoritePathStore(storage)
            store.add(root, ["proyecto"], kind="directory")

            command = LoadedCommand(
                definition=CommandDefinition(
                    addon_id="test",
                    command_id="read",
                    title="Read",
                    description="",
                    examples=("leer archivo [archivo]",),
                    parameters=(
                        ParameterDefinition(name="archivo", label="archivo", kind="file"),
                    ),
                ),
                handler=lambda command_id, parameters, raw_text, context: "ok",
                addon_dir=Path.cwd(),
            )
            match = CommandMatch(command=command, score=0.9, example="leer archivo [archivo]", parameters={"archivo": "enero"})
            window = FloatingCommandWindow.__new__(FloatingCommandWindow)
            window.favorite_store = store
            window._addon_parameter_suggestions = lambda match: []

            rows = FloatingCommandWindow._build_suggestion_rows(window, [match])

            self.assertEqual(rows[0].parameters["archivo"], str(target.resolve()))

    def test_history_boost_ranks_frequent_command_first(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            history = CommandHistoryStore(Path(tmpdir) / "history.json")
            for _ in range(4):
                history.record("test.frequent", "frequent")

            rare = LoadedCommand(
                definition=CommandDefinition(
                    addon_id="test",
                    command_id="rare",
                    title="Rare",
                    description="",
                    examples=("rare",),
                ),
                handler=lambda command_id, parameters, raw_text, context: "rare",
                addon_dir=Path.cwd(),
            )
            frequent = LoadedCommand(
                definition=CommandDefinition(
                    addon_id="test",
                    command_id="frequent",
                    title="Frequent",
                    description="",
                    examples=("frequent",),
                ),
                handler=lambda command_id, parameters, raw_text, context: "frequent",
                addon_dir=Path.cwd(),
            )
            rows_input = [
                CommandMatch(command=rare, score=0.80, example="rare", parameters={}),
                CommandMatch(command=frequent, score=0.74, example="frequent", parameters={}),
            ]
            window = FloatingCommandWindow.__new__(FloatingCommandWindow)
            window.history_store = history
            window._addon_parameter_suggestions = lambda match: []

            rows = FloatingCommandWindow._build_suggestion_rows(window, rows_input)

            self.assertEqual(rows[0].match.command.definition.full_id, "test.frequent")

    def test_history_keeps_recent_queries_in_navigation_order(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            storage = Path(tmpdir) / "history.json"
            history = CommandHistoryStore(storage)
            history.record("test.first", "primero")
            history.record("test.second", "segundo")
            history.record("test.first", "primero")

            self.assertEqual(history.recent_queries(), ["primero", "segundo"])
            self.assertEqual(CommandHistoryStore(storage).recent_queries(), ["primero", "segundo"])

    def test_arrow_keys_navigate_history_and_restore_the_draft(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            history = CommandHistoryStore(Path(tmpdir) / "history.json")
            history.record("test.first", "primero")
            history.record("test.second", "segundo")

            window = FloatingCommandWindow.__new__(FloatingCommandWindow)
            window.history_store = history
            window.query_var = _FakeVar("borrador")
            window._suggestion_rows = [object()]
            window._suggestions = [object()]
            window._favorite_path_suggestion_matches = [object()]
            window._history_index = None
            window._history_draft = ""
            window._history_applying = False
            window._selected_index = 0

            self.assertEqual(FloatingCommandWindow._move_selection_up(window), "break")
            self.assertEqual(window.query_var.get(), "segundo")
            self.assertEqual(window._suggestion_rows, [])
            self.assertEqual(window._suggestions, [])
            self.assertEqual(window._favorite_path_suggestion_matches, [])
            self.assertEqual(FloatingCommandWindow._move_selection_up(window), "break")
            self.assertEqual(window.query_var.get(), "primero")
            self.assertEqual(FloatingCommandWindow._move_selection_down(window), "break")
            self.assertEqual(window.query_var.get(), "segundo")
            self.assertEqual(FloatingCommandWindow._move_selection_down(window), "break")
            self.assertEqual(window.query_var.get(), "borrador")
            self.assertIsNone(window._history_index)

    def test_enter_with_pending_debounce_refreshes_before_execution(self):
        executed: list[str] = []

        def handler(command_id, parameters, raw_text, context):
            executed.append(raw_text)
            return "ok"

        command = LoadedCommand(
            definition=CommandDefinition(
                addon_id="test",
                command_id="run",
                title="Run",
                description="",
                examples=("run",),
            ),
            handler=handler,
            addon_dir=Path.cwd(),
        )
        match = CommandMatch(command=command, score=1.0, example="run", parameters={})
        window = FloatingCommandWindow.__new__(FloatingCommandWindow)
        window.root = _FakeRoot()
        window.app_root = Path.cwd()
        window.favorite_store = None
        window.application_index = None
        window.running_application_index = None
        window.query_var = _FakeVar("run")
        window.status_var = _FakeVar("")
        window.matcher = _FakeMatcher(match)
        window._debounce_after_id = "pending"
        window._execute_after_refresh = False
        window._suggestion_rows = []
        window._suggestions = []
        window._selected_index = 0
        window._build_suggestion_rows = lambda matches: [SuggestionRow(matches[0], {}, 1.0)]
        window._render_suggestions = lambda: None
        window._set_output = lambda value: None
        window._render_initial_status = lambda: None
        window._clear_query_after_execution = lambda: None

        def refresh() -> None:
            window._suggestion_rows = [SuggestionRow(match, {}, 1.0)]
            FloatingCommandWindow._execute_selected(window, _from_refreshed_suggestions=True)

        window._refresh_suggestions = refresh

        result = FloatingCommandWindow._execute_selected(window)

        self.assertEqual(result, "break")
        self.assertEqual(window.root.cancelled, ["pending"])
        self.assertEqual(executed, ["run"])

    def test_stale_background_search_result_is_ignored(self):
        command = LoadedCommand(
            definition=CommandDefinition(
                addon_id="test",
                command_id="run",
                title="Run",
                description="",
                examples=("run",),
            ),
            handler=lambda command_id, parameters, raw_text, context: "ok",
            addon_dir=Path.cwd(),
        )
        match = CommandMatch(command=command, score=1.0, example="run", parameters={})
        current_row = SuggestionRow(match, {}, 1.0)
        window = FloatingCommandWindow.__new__(FloatingCommandWindow)
        window.root = _FakeRoot()
        window.query_var = _FakeVar("new")
        window._search_results = queue.Queue()
        window._query_generation = 2
        window._search_pending = True
        window._suggestions = []
        window._suggestion_rows = []
        window._favorite_path_suggestion_matches = []
        window._selected_index = 0
        window._execute_after_refresh = False
        rendered: list[bool] = []
        window._render_suggestions = lambda: rendered.append(True)

        window._search_results.put(
            SuggestionSearchResult(1, "old", (match,), (current_row,), ())
        )
        window._search_results.put(
            SuggestionSearchResult(2, "new", (match,), (current_row,), ())
        )

        FloatingCommandWindow._poll_search_results(window)

        self.assertEqual(window._suggestion_rows, [current_row])
        self.assertFalse(window._search_pending)
        self.assertEqual(rendered, [True])
        self.assertEqual(window.root.scheduled[0][0], 40)

    def test_background_worker_returns_search_data_without_touching_tk(self):
        command = LoadedCommand(
            definition=CommandDefinition(
                addon_id="test",
                command_id="run",
                title="Run",
                description="",
                examples=("run",),
            ),
            handler=lambda command_id, parameters, raw_text, context: "ok",
            addon_dir=Path.cwd(),
        )
        match = CommandMatch(command=command, score=1.0, example="run", parameters={})
        row = SuggestionRow(match, {}, 1.0)
        window = FloatingCommandWindow.__new__(FloatingCommandWindow)
        window._search_stop = threading.Event()
        window._search_requests = queue.Queue(maxsize=1)
        window._search_results = queue.Queue()
        window.matcher = _FakeMatcher(match)
        window._build_suggestion_rows = lambda matches, errors, raw_text: [row]
        window._favorite_path_matches_for_match = lambda current: []

        worker = threading.Thread(target=FloatingCommandWindow._search_worker_loop, args=(window,))
        worker.start()
        window._search_requests.put((1, "run"))
        result = window._search_results.get(timeout=1)
        window._search_stop.set()
        window._search_requests.put(None)
        worker.join(timeout=1)

        self.assertEqual(result.query, "run")
        self.assertEqual(list(result.rows), [row])

    def test_click_completes_the_exact_suggestion_with_pending_debounce(self):
        executed: list[str] = []
        applied: list[SuggestionRow] = []

        def command(name: str) -> LoadedCommand:
            return LoadedCommand(
                definition=CommandDefinition(
                    addon_id="test",
                    command_id=name,
                    title=name.title(),
                    description="",
                    examples=(name,),
                ),
                handler=lambda command_id, parameters, raw_text, context: executed.append(command_id),
                addon_dir=Path.cwd(),
            )

        first = command("first")
        second = command("second")
        window = FloatingCommandWindow.__new__(FloatingCommandWindow)
        window.root = _FakeRoot()
        window.app_root = Path.cwd()
        window.favorite_store = None
        window.application_index = None
        window.running_application_index = None
        window.query_var = _FakeVar("sec")
        window.status_var = _FakeVar("")
        window._debounce_after_id = "pending"
        window._execute_after_refresh = False
        window._suggestion_rows = [
            SuggestionRow(CommandMatch(first, 0.9, "first", {}), {}, 0.9),
            SuggestionRow(CommandMatch(second, 0.9, "second", {}), {}, 0.9),
        ]
        window._selected_index = 0
        window._apply_suggestion_row_to_query = lambda row: applied.append(row)

        result = FloatingCommandWindow._select_suggestion(window, 1)

        self.assertEqual(result, "break")
        self.assertEqual(window.root.cancelled, ["pending"])
        self.assertEqual(window._selected_index, 1)
        self.assertEqual(applied, [window._suggestion_rows[1]])
        self.assertEqual(executed, [])

    def test_click_completes_a_low_score_suggestion_without_executing(self):
        executed: list[str] = []
        applied: list[SuggestionRow] = []
        command = LoadedCommand(
            definition=CommandDefinition(
                addon_id="test",
                command_id="low_score",
                title="Low score",
                description="",
                examples=("low score",),
            ),
            handler=lambda command_id, parameters, raw_text, context: executed.append(command_id),
            addon_dir=Path.cwd(),
        )
        window = FloatingCommandWindow.__new__(FloatingCommandWindow)
        window.root = _FakeRoot()
        window.app_root = Path.cwd()
        window.favorite_store = None
        window.application_index = None
        window.running_application_index = None
        window.query_var = _FakeVar("low")
        window.status_var = _FakeVar("")
        window._debounce_after_id = None
        window._execute_after_refresh = False
        window._suggestion_rows = [
            SuggestionRow(CommandMatch(command, 0.30, "low score", {}), {}, 0.30),
        ]
        window._selected_index = 0
        window._apply_suggestion_row_to_query = lambda row: applied.append(row)

        result = FloatingCommandWindow._select_suggestion(window, 0)

        self.assertEqual(result, "break")
        self.assertEqual(applied, [window._suggestion_rows[0]])
        self.assertEqual(executed, [])


class _FakeRoot:
    def __init__(self):
        self.cancelled: list[str] = []
        self.scheduled: list[tuple[int, object]] = []

    def after_cancel(self, after_id):
        self.cancelled.append(after_id)

    def after_idle(self, callback):
        callback()

    def after(self, delay, callback):
        self.scheduled.append((delay, callback))
        return f"after-{len(self.scheduled)}"


class _FakeVar:
    def __init__(self, value: str):
        self.value = value

    def get(self):
        return self.value

    def set(self, value: str):
        self.value = value


class _FakeMatcher:
    def __init__(self, match: CommandMatch):
        self.match = match

    def search(self, query: str, limit: int = 6):
        return [self.match]


if __name__ == "__main__":
    unittest.main()
