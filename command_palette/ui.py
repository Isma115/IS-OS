from __future__ import annotations

from dataclasses import dataclass
import queue
import re
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, simpledialog, ttk

from .automation import AutomationError, AutomationService, AutomationStore
from .automation_ui import AutomationEditor
from .applications import ApplicationIndex, RunningApplicationIndex
from .favorites import FavoritePath, FavoritePathMatch, FavoritePathStore, parse_aliases
from .global_python import ADDON_ID, load_global_python_commands
from .history import CommandHistoryStore
from .matcher import CommandMatcher
from .models import CommandMatch, ExecutionContext, LoadedCommand, ParameterDefinition, ParameterSuggestion
from .resource_usage import application_ram_bytes, format_ram_bytes
from .script_availability import ScriptAvailabilityStore
from .script_availability_ui import ScriptAvailabilityEditor


PLACEHOLDER_RE = re.compile(r"\[([A-Za-z_][A-Za-z0-9_]*)\]")
RAM_REFRESH_MS = 1_000
SEARCH_RESULT_POLL_MS = 40


@dataclass(frozen=True)
class SuggestionRow:
    match: CommandMatch
    parameters: dict[str, str]
    display_score: float
    addon_suggestion: ParameterSuggestion | None = None


@dataclass(frozen=True)
class SuggestionSearchResult:
    generation: int
    query: str
    suggestions: tuple[CommandMatch, ...]
    rows: tuple[SuggestionRow, ...]
    favorite_matches: tuple[FavoritePathMatch, ...]
    error: str | None = None


class FloatingCommandWindow:
    def __init__(
        self,
        root: tk.Tk,
        app_root: Path,
        commands: list[LoadedCommand],
        load_errors: list[str],
        trigger_queue: "queue.Queue[None]",
        favorite_store: FavoritePathStore,
        history_store: CommandHistoryStore,
        application_index: ApplicationIndex,
        running_application_index: RunningApplicationIndex,
        resource_root: Path | None = None,
        *,
        script_availability_store: ScriptAvailabilityStore | None = None,
        python_scripts_dir: Path | None = None,
        python_addons_enabled: bool = True,
    ) -> None:
        self.root = root
        self.app_root = app_root
        self.resource_root = resource_root or app_root
        self._base_commands = [command for command in commands if command.definition.addon_id != ADDON_ID]
        self.commands = list(commands)
        self._static_load_errors = [
            error for error in load_errors if not error.startswith("Scripts Python de IS-OS:")
        ]
        self.load_errors = list(load_errors)
        self.trigger_queue = trigger_queue
        self.favorite_store = favorite_store
        self.history_store = history_store
        self.application_index = application_index
        self.running_application_index = running_application_index
        self.script_availability_store = script_availability_store
        self.python_scripts_dir = python_scripts_dir
        self.python_addons_enabled = python_addons_enabled
        self._script_availability_editor: ScriptAvailabilityEditor | None = None
        self.matcher = CommandMatcher(self.commands)
        self.automation_store = AutomationStore(app_root / "data" / "automations.json")
        self.automation_service = AutomationService(
            root,
            self.automation_store,
            self._execute_automation_command,
            self._report_automation,
            lambda: getattr(self, "window", None),
        )

        self.window = tk.Toplevel(root)
        self.window.withdraw()
        self.window.title("Comandos")
        self.window.resizable(False, False)
        self.window.protocol("WM_DELETE_WINDOW", self.hide)

        self.query_var = tk.StringVar()
        self.status_var = tk.StringVar()
        self._debounce_after_id: str | None = None
        self._execute_after_refresh = False
        self._query_generation = 0
        self._search_pending = False
        self._search_requests: "queue.Queue[tuple[int, str] | None]" = queue.Queue(maxsize=1)
        self._search_results: "queue.Queue[SuggestionSearchResult]" = queue.Queue()
        self._search_stop = threading.Event()
        self._search_worker = threading.Thread(
            target=self._search_worker_loop,
            name="is-os-suggestion-search",
            daemon=True,
        )
        self._suggestions: list[CommandMatch] = []
        self._suggestion_rows: list[SuggestionRow] = []
        self._favorite_path_suggestion_matches: list[FavoritePathMatch] = []
        self._selected_index = 0
        self._history_index: int | None = None
        self._history_draft = ""
        self._history_applying = False
        self._history_browsing = False
        self._minimized = False
        self._drag_start: tuple[int, int] | None = None
        self._route_button_visible = False
        self._suggestions_overlay_visible = False
        self._positioned_once = False

        self._build_ui()
        self._bind_events()
        self._poll_trigger_queue()
        self._update_ram_label()
        self._render_initial_status()
        self._search_worker.start()
        self.root.after(SEARCH_RESULT_POLL_MS, self._poll_search_results)

    def show(self, bring_to_front: bool = False) -> None:
        self._set_minimized(False)
        self._center_if_needed()
        self.window.deiconify()
        if bring_to_front:
            self._bring_to_front_once(self.window)
        self.entry.focus_set()

    def hide(self) -> None:
        self.window.withdraw()

    def close(self) -> None:
        """Stop the background suggestion worker when the application exits."""
        self._search_stop.set()
        self._replace_search_request(None)

    def toggle_visibility(self, bring_to_front: bool = True) -> None:
        """Show the palette when hidden or inactive, and hide it when active."""
        if self.window.state() == "withdrawn" or self.window.focus_displayof() is None:
            self.show(bring_to_front=bring_to_front)
        else:
            self.hide()

    def _build_ui(self) -> None:
        self.window.configure(bg="#202124")
        self.header = tk.Frame(self.window, bg="#202124", height=28)
        self.header.pack(fill=tk.X)

        self.title = tk.Label(
            self.header,
            text="Comandos",
            fg="#f1f3f4",
            bg="#202124",
            font=("Arial", 11, "bold"),
        )
        self.title.pack(side=tk.LEFT, padx=10)

        self.ram_usage_var = tk.StringVar(value="RAM: calculando...")
        tk.Label(
            self.header,
            textvariable=self.ram_usage_var,
            fg="#9aa0a6",
            bg="#202124",
            font=("Arial", 9),
        ).pack(side=tk.LEFT, padx=(2, 8))

        minimize = _make_flat_button(
            self.header,
            text="-",
            width=3,
            command=lambda: self._set_minimized(not self._minimized),
        )
        minimize.pack(side=tk.RIGHT, padx=(0, 6), pady=3)

        close = _make_flat_button(
            self.header,
            text="x",
            width=3,
            command=self.hide,
        )
        close.pack(side=tk.RIGHT, padx=(0, 4), pady=3)

        routes = _make_flat_button(
            self.header,
            text="Rutas",
            width=7,
            command=self._open_favorite_manager,
        )
        routes.pack(side=tk.RIGHT, padx=(0, 6), pady=3)

        scripts = _make_flat_button(
            self.header,
            text="Scripts",
            width=8,
            command=self._open_script_availability_editor,
        )
        scripts.pack(side=tk.RIGHT, padx=(0, 6), pady=3)

        self.body = tk.Frame(self.window, bg="#202124", padx=10, pady=10)
        self.body.pack(fill=tk.BOTH, expand=True)

        self.entry_row = tk.Frame(self.body, bg="#202124")
        self.entry_row.pack(fill=tk.X)

        self.entry = ttk.Entry(self.entry_row, textvariable=self.query_var, width=68)
        self.entry.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.route_button = _make_flat_button(
            self.entry_row,
            text="Ruta...",
            width=8,
            command=self._choose_route_for_current_command,
            bg="#3c4043",
        )

        self.suggestions_frame = tk.Frame(
            self.body,
            bg="#202124",
            highlightthickness=1,
            highlightbackground="#303134",
        )

        self.status = tk.Label(
            self.body,
            textvariable=self.status_var,
            anchor="w",
            justify=tk.LEFT,
            fg="#bdc1c6",
            bg="#202124",
            wraplength=620,
        )
        self.status.pack(fill=tk.X, pady=(8, 0))

        self.output = tk.Text(
            self.body,
            height=8,
            width=76,
            wrap=tk.WORD,
            bg="#111315",
            fg="#e8eaed",
            insertbackground="#e8eaed",
            relief=tk.FLAT,
        )
        self.output.pack(fill=tk.BOTH, pady=(8, 0))
        self.output.configure(state=tk.DISABLED)

    def _bind_events(self) -> None:
        self.query_var.trace_add("write", self._on_query_change)
        self.body.bind("<Button-1>", self._on_background_click, add="+")
        self.header.bind("<Button-1>", self._on_background_click, add="+")
        self.entry.bind("<Button-1>", self._restore_suggestions_on_entry_interaction, add="+")
        self.entry.bind("<FocusIn>", self._restore_suggestions_on_entry_interaction, add="+")
        self.entry.bind("<Return>", self._execute_selected)
        self.entry.bind("<Tab>", self._accept_first_suggestion)
        self.entry.bind("<Down>", self._move_selection_down)
        self.entry.bind("<Up>", self._move_selection_up)
        self.window.bind("<Escape>", lambda _event: self.hide())

        self.header.bind("<ButtonPress-1>", self._start_drag)
        self.header.bind("<B1-Motion>", self._drag)
        self.title.bind("<ButtonPress-1>", self._start_drag)
        self.title.bind("<B1-Motion>", self._drag)

    def _render_initial_status(self) -> None:
        if not self.commands:
            self.status_var.set("No hay comandos cargados. Revisa la carpeta addons.")
            return

        text = f"{len(self.commands)} comandos cargados desde addons. {len(self.favorite_store.list())} rutas preferidas."
        if self.load_errors:
            text += " Errores: " + " | ".join(self.load_errors)
        self.status_var.set(text)

    def _on_background_click(self, _event=None) -> None:
        self._hide_suggestions_overlay()

    def _restore_suggestions_on_entry_interaction(self, _event=None) -> None:
        if self.query_var.get().strip() and self._suggestion_rows:
            self._show_suggestions_overlay()

    def _update_ram_label(self) -> None:
        try:
            self.ram_usage_var.set(f"RAM: {format_ram_bytes(application_ram_bytes())}")
        except Exception:
            self.ram_usage_var.set("RAM: N/D")
        self.root.after(RAM_REFRESH_MS, self._update_ram_label)

    def _on_query_change(self, *_args) -> None:
        if self._debounce_after_id is not None:
            self.root.after_cancel(self._debounce_after_id)
        if not getattr(self, "_history_applying", False):
            self._reset_history_navigation()
        self._query_generation += 1
        self._search_pending = False
        self._suggestions = []
        self._suggestion_rows = []
        self._favorite_path_suggestion_matches = []
        self._selected_index = 0
        self._hide_suggestions_overlay()
        self._debounce_after_id = self.root.after(500, self._refresh_suggestions)

    def _refresh_suggestions(self) -> None:
        self._debounce_after_id = None
        query = self.query_var.get().strip()
        generation = self._query_generation
        if not query:
            self._search_pending = False
            self._suggestions = []
            self._suggestion_rows = []
            self._favorite_path_suggestion_matches = []
            self._selected_index = 0
            self._render_suggestions()
            if self._execute_after_refresh:
                self._execute_after_refresh = False
                self._execute_selected(_from_refreshed_suggestions=True)
            return

        self._search_pending = True
        self.status_var.set("Buscando sugerencias...")
        self._replace_search_request((generation, query))

    def _replace_search_request(self, request: tuple[int, str] | None) -> None:
        """Keep at most one queued query; stale running results are ignored."""
        while True:
            try:
                self._search_requests.get_nowait()
            except queue.Empty:
                break
        try:
            self._search_requests.put_nowait(request)
        except queue.Full:
            return

    def _search_worker_loop(self) -> None:
        while not self._search_stop.is_set():
            request = self._search_requests.get()
            if request is None or self._search_stop.is_set():
                return

            generation, query = request
            errors: list[str] = []
            try:
                suggestions = tuple(self.matcher.search(query, limit=12))
                rows = tuple(self._build_suggestion_rows(list(suggestions), errors, query))
                best_match = rows[0].match if rows else None
                favorite_matches = tuple(self._favorite_path_matches_for_match(best_match))
                error = " | ".join(errors) if errors else None
            except Exception as exc:
                suggestions = ()
                rows = ()
                favorite_matches = ()
                error = str(exc)

            self._search_results.put(
                SuggestionSearchResult(
                    generation=generation,
                    query=query,
                    suggestions=suggestions,
                    rows=rows,
                    favorite_matches=favorite_matches,
                    error=error,
                )
            )

    def _poll_search_results(self) -> None:
        try:
            while True:
                result = self._search_results.get_nowait()
                current_query = self.query_var.get().strip()
                if result.generation != self._query_generation or result.query != current_query:
                    continue

                self._search_pending = False
                self._suggestions = list(result.suggestions)
                self._suggestion_rows = list(result.rows)
                self._favorite_path_suggestion_matches = list(result.favorite_matches)
                self._selected_index = 0
                self._render_suggestions()
                if result.error:
                    self.status_var.set(f"No se pudieron cargar algunas sugerencias: {result.error}")
                if self._execute_after_refresh:
                    self._execute_after_refresh = False
                    self._execute_selected(_from_refreshed_suggestions=True)
        except queue.Empty:
            pass

        try:
            self.root.after(SEARCH_RESULT_POLL_MS, self._poll_search_results)
        except tk.TclError:
            return

    def _render_suggestions(self) -> None:
        for child in self.suggestions_frame.winfo_children():
            child.destroy()

        if getattr(self, "_history_browsing", False):
            self._hide_suggestions_overlay()
            self._update_route_button(None)
            return

        if not self.query_var.get().strip():
            self._hide_suggestions_overlay()
            self._update_route_button(None)
            self._render_initial_status()
            return

        if not self._suggestion_rows:
            self._hide_suggestions_overlay()
            self._update_route_button(None)
            self.status_var.set("Sin coincidencias.")
            return

        best_row = self._suggestion_rows[0]
        best = best_row.match
        self._update_route_button(best)
        self.status_var.set(
            f"Mejor coincidencia: {_command_label_from_example(best.example, best.command.definition.title)} ({best_row.display_score:.0%}). Enter para ejecutar."
        )

        for index, row_data in enumerate(self._suggestion_rows):
            selected = index == self._selected_index
            bg = "#3c4043" if selected else "#202124"
            fg = "#ffffff" if selected else "#e8eaed"
            row = tk.Label(
                self.suggestions_frame,
                text=_format_suggestion_row_text(row_data),
                anchor="w",
                bg=bg,
                fg=fg,
                padx=8,
                pady=5,
                cursor="hand2",
            )
            row.pack(fill=tk.X, pady=1)
            row.bind("<Button-1>", lambda _event, i=index: self._select_suggestion(i))

        self._render_favorite_path_suggestions(
            best,
            getattr(self, "_favorite_path_suggestion_matches", None),
        )
        self._show_suggestions_overlay()

    def _execute_selected(
        self,
        _event=None,
        *,
        _from_refreshed_suggestions: bool = False,
        explicit_suggestion: bool = False,
    ) -> str:
        if not _from_refreshed_suggestions and (
            self._debounce_after_id is not None or getattr(self, "_search_pending", False)
        ):
            self._execute_after_refresh = True
            if self._debounce_after_id is not None:
                self.root.after_cancel(self._debounce_after_id)
                self._debounce_after_id = None
            self.status_var.set("Completando sugerencia...")
            if not getattr(self, "_search_pending", False):
                self.root.after_idle(self._refresh_suggestions)
            return "break"

        if not self._suggestion_rows:
            self._refresh_suggestions()
        if not self._suggestion_rows:
            self._set_output("No hay ningun comando suficientemente parecido.")
            return "break"

        row = self._suggestion_rows[self._selected_index]
        match = row.match
        if match.score < 0.45 and not explicit_suggestion:
            self._set_output("La coincidencia es demasiado baja para ejecutar el comando.")
            return "break"

        missing = [
            param.label
            for param in match.command.definition.parameters
            if param.required and not row.parameters.get(param.name)
        ]
        if missing:
            if match.command.definition.full_id == "favorite_paths.add_favorite_path":
                self._execute_add_favorite_path_interactive(row)
                return "break"
            self._set_output("Faltan parametros: " + ", ".join(missing))
            return "break"

        context = ExecutionContext(
            app_root=self.app_root,
            addon_dir=match.command.addon_dir,
            resource_root=getattr(self, "resource_root", self.app_root),
            favorite_paths=self.favorite_store,
            application_index=self.application_index,
            running_application_index=self.running_application_index,
            automation_service=getattr(self, "automation_service", None),
            automation_editor=getattr(self, "_open_automation_editor", None),
            root_window=getattr(self, "window", None),
            script_availability_editor=getattr(self, "_open_script_availability_editor", None),
            script_availability_store=getattr(self, "script_availability_store", None),
        )
        parameters = self._resolve_path_parameters(match, row.parameters)
        try:
            result = match.command.handler(
                match.command.definition.command_id,
                parameters,
                self.query_var.get(),
                context,
            )
        except Exception as exc:
            self._set_output(f"Error ejecutando {match.command.definition.title}: {exc}")
            return "break"

        self._set_output(str(result) if result is not None else "Comando ejecutado.")
        self._record_command_history(match.command.definition.full_id)
        self._render_initial_status()
        self._clear_query_after_execution()
        return "break"

    def _select_suggestion(self, index: int) -> str:
        if not 0 <= index < len(self._suggestion_rows):
            return "break"

        if self._debounce_after_id is not None:
            self.root.after_cancel(self._debounce_after_id)
            self._debounce_after_id = None
        self._execute_after_refresh = False
        self._selected_index = index
        self._apply_suggestion_row_to_query(self._suggestion_rows[index])
        return "break"

    def _accept_first_suggestion(self, _event=None) -> str:
        if not self._suggestion_rows:
            self._refresh_suggestions()
        if not self._suggestion_rows:
            return "break"

        self._apply_suggestion_row_to_query(self._suggestion_rows[0])
        self._selected_index = 0
        return "break"

    def _move_selection_down(self, _event=None) -> str:
        return self._move_history_down()

    def _move_selection_up(self, _event=None) -> str:
        return self._move_history_up()

    def _begin_history_navigation(self) -> None:
        self._history_browsing = True
        debounce_after_id = getattr(self, "_debounce_after_id", None)
        if debounce_after_id is not None:
            self.root.after_cancel(debounce_after_id)
            self._debounce_after_id = None
        self._search_pending = False
        self._suggestions = []
        self._suggestion_rows = []
        self._favorite_path_suggestion_matches = []
        self._selected_index = 0
        self._hide_suggestions_overlay()

    def _move_history_up(self) -> str:
        self._begin_history_navigation()
        queries = self.history_store.recent_queries()
        if not queries:
            return "break"

        if self._history_index is None:
            self._history_draft = self.query_var.get()
            self._history_index = 0
        else:
            self._history_index = min(self._history_index + 1, len(queries) - 1)

        self._set_query_from_history(queries[self._history_index])
        return "break"

    def _move_history_down(self) -> str:
        self._begin_history_navigation()
        if self._history_index is None:
            return "break"

        queries = self.history_store.recent_queries()
        if not queries:
            self._reset_history_navigation()
            return "break"

        if self._history_index == 0:
            self._history_index = None
            self._history_browsing = False
            self._set_query_from_history(self._history_draft)
            self._history_draft = ""
        else:
            self._history_index -= 1
            self._set_query_from_history(queries[self._history_index])
        return "break"

    def _set_query_from_history(self, query: str) -> None:
        self._history_applying = True
        try:
            self.query_var.set(query)
        finally:
            self._history_applying = False
        self._selected_index = 0

    def _reset_history_navigation(self) -> None:
        self._history_index = None
        self._history_draft = ""
        self._history_browsing = False

    def _set_output(self, value: str) -> None:
        self.output.configure(state=tk.NORMAL)
        self.output.delete("1.0", tk.END)
        self.output.insert(tk.END, value)
        self.output.configure(state=tk.DISABLED)

    def _execute_add_favorite_path_interactive(self, row: SuggestionRow) -> None:
        params = dict(row.parameters)
        selected = params.get("ruta", "").strip()
        if not selected:
            selected = self._ask_favorite_path(_path_kind_from_query(self.query_var.get()), self.window)
        if not selected:
            return

        aliases_text = params.get("alias", "").strip()
        if not aliases_text:
            default_alias = Path(selected).stem if Path(selected).is_file() else Path(selected).name
            aliases_text = simpledialog.askstring(
                "Alias de ruta",
                "Alias separados por coma o punto y coma:",
                initialvalue=default_alias,
                parent=self.window,
            )
        if aliases_text is None:
            return

        favorite = self.favorite_store.add(selected, parse_aliases(aliases_text))
        self._set_output(f"Ruta preferida guardada: {favorite.name} -> {favorite.path}")
        self._record_command_history(row.match.command.definition.full_id)
        self._render_initial_status()
        self._clear_query_after_execution()

    def _clear_query_after_execution(self) -> None:
        if self._debounce_after_id is not None:
            self.root.after_cancel(self._debounce_after_id)
            self._debounce_after_id = None
        self.query_var.set("")
        self._suggestions = []
        self._suggestion_rows = []
        self._favorite_path_suggestion_matches = []
        self._selected_index = 0
        self._render_suggestions()
        self.entry.focus_set()

    def _resolve_path_parameters(self, match: CommandMatch, parameters: dict[str, str] | None = None) -> dict[str, str]:
        parameters = dict(parameters or match.parameters)
        for param in match.command.definition.parameters:
            if not param.is_path_like:
                continue
            raw_value = parameters.get(param.name, "").strip()
            if not raw_value:
                continue
            if Path(raw_value).expanduser().exists():
                continue
            favorite = self.favorite_store.best_referenced_path(raw_value, kind=param.kind)
            if favorite is not None:
                parameters[param.name] = favorite.path
        return parameters

    def _build_suggestion_rows(
        self,
        matches: list[CommandMatch],
        errors: list[str] | None = None,
        raw_text: str | None = None,
    ) -> list[SuggestionRow]:
        rows: list[SuggestionRow] = []
        for match in matches:
            if errors is None:
                addon_suggestions = self._addon_parameter_suggestions(match)
            else:
                addon_suggestions = self._addon_parameter_suggestions(match, errors, raw_text)
            if addon_suggestions:
                for suggestion in addon_suggestions[:4]:
                    parameters = dict(match.parameters)
                    parameters[suggestion.parameter] = suggestion.value
                    parameters, inferred_score = self._infer_path_parameters(match, parameters)
                    rows.append(
                        SuggestionRow(
                            match=match,
                            parameters=parameters,
                            display_score=min(1.0, max(match.score, suggestion.score, inferred_score)),
                            addon_suggestion=suggestion,
                        )
                    )
                continue
            parameters, inferred_score = self._infer_path_parameters(match, dict(match.parameters))
            rows.append(
                SuggestionRow(
                    match=match,
                    parameters=parameters,
                    display_score=min(1.0, max(match.score, inferred_score)),
                )
            )
        return self._rank_suggestion_rows(rows)[:8]

    def _rank_suggestion_rows(self, rows: list[SuggestionRow]) -> list[SuggestionRow]:
        ranked: list[SuggestionRow] = []
        for row in rows:
            boost = self._history_boost(row.match.command.definition.full_id)
            ranked.append(
                SuggestionRow(
                    match=row.match,
                    parameters=row.parameters,
                    display_score=min(1.0, row.display_score + boost),
                    addon_suggestion=row.addon_suggestion,
                )
            )
        return sorted(ranked, key=lambda item: item.display_score, reverse=True)

    def _history_boost(self, command_id: str) -> float:
        history_store = getattr(self, "history_store", None)
        if history_store is None:
            return 0.0
        return history_store.score_boost(command_id)

    def _record_command_history(self, command_id: str) -> None:
        history_store = getattr(self, "history_store", None)
        if history_store is None:
            return
        history_store.record(command_id, self.query_var.get())

    def _infer_path_parameters(self, match: CommandMatch, parameters: dict[str, str]) -> tuple[dict[str, str], float]:
        inferred_score = 0.0
        for param in match.command.definition.parameters:
            if not param.is_path_like:
                continue

            raw_value = parameters.get(param.name, "").strip()
            if not raw_value or Path(raw_value).expanduser().exists():
                continue

            favorite = self.favorite_store.best_referenced_path(raw_value, kind=param.kind)
            if favorite is None:
                continue

            parameters[param.name] = favorite.path
            inferred_score = max(inferred_score, favorite.score)
        return parameters, inferred_score

    def _favorite_path_matches_for_match(self, match: CommandMatch | None) -> list[FavoritePathMatch]:
        context = self._path_context_for_match(match)
        if context is None or self.favorite_store is None:
            return []

        param, typed_value = context
        min_score = 0.0 if not typed_value.strip() else 0.35
        return self.favorite_store.match_referenced_paths(
            typed_value,
            kind=param.kind,
            limit=4,
            min_score=min_score,
        )

    def _render_favorite_path_suggestions(
        self,
        match: CommandMatch,
        favorite_matches: list[FavoritePathMatch] | None = None,
    ) -> None:
        favorites = (
            self._favorite_path_matches_for_match(match)
            if favorite_matches is None
            else favorite_matches
        )
        if not favorites:
            return

        header = tk.Label(
            self.suggestions_frame,
            text="Rutas preferidas",
            anchor="w",
            bg="#202124",
            fg="#bdc1c6",
            padx=8,
            pady=4,
        )
        header.pack(fill=tk.X, pady=(6, 1))

        for favorite_match in favorites:
            row = tk.Frame(self.suggestions_frame, bg="#202124")
            row.pack(fill=tk.X, pady=1)

            label = tk.Label(
                row,
                text=f"{favorite_match.matched_alias} -> {favorite_match.path}  {favorite_match.score:.0%}",
                anchor="w",
                bg="#202124",
                fg="#e8eaed",
                padx=8,
                pady=4,
            )
            label.pack(side=tk.LEFT, fill=tk.X, expand=True)

            use_button = _make_flat_button(
                row,
                text="Usar",
                width=6,
                command=lambda item=favorite_match, m=match: self._insert_path_value(m, item.path),
                bg="#3c4043",
            )
            use_button.pack(side=tk.RIGHT, padx=(4, 0))

    def _show_suggestions_overlay(self) -> None:
        self.body.update_idletasks()
        x = self.entry_row.winfo_x()
        y = self.entry_row.winfo_y() + self.entry_row.winfo_height() + 6
        width = max(self.entry_row.winfo_width(), 1)
        available_height = max(self.body.winfo_height() - y - 8, 90)
        requested_height = max(self.suggestions_frame.winfo_reqheight(), 1)
        height = min(requested_height, available_height, 260)
        self.suggestions_frame.place(x=x, y=y, width=width, height=height)
        self.suggestions_frame.lift()
        self._suggestions_overlay_visible = True

    def _hide_suggestions_overlay(self) -> None:
        if not getattr(self, "_suggestions_overlay_visible", False):
            return
        self.suggestions_frame.place_forget()
        self._suggestions_overlay_visible = False

    def _addon_parameter_suggestions(
        self,
        match: CommandMatch,
        errors: list[str] | None = None,
        raw_text: str | None = None,
    ) -> list[ParameterSuggestion]:
        suggester = match.command.suggester
        if suggester is None:
            return []

        context = ExecutionContext(
            app_root=self.app_root,
            addon_dir=match.command.addon_dir,
            resource_root=getattr(self, "resource_root", self.app_root),
            favorite_paths=self.favorite_store,
            application_index=self.application_index,
            running_application_index=self.running_application_index,
            automation_service=getattr(self, "automation_service", None),
            automation_editor=getattr(self, "_open_automation_editor", None),
            root_window=self.window,
            script_availability_editor=getattr(self, "_open_script_availability_editor", None),
            script_availability_store=getattr(self, "script_availability_store", None),
        )
        try:
            raw_suggestions = suggester(
                match.command.definition.command_id,
                dict(match.parameters),
                self.query_var.get() if raw_text is None else raw_text,
                context,
            )
        except Exception as exc:
            if errors is not None:
                errors.append(str(exc))
            return []

        suggestions = [_coerce_parameter_suggestion(item) for item in raw_suggestions or []]
        return [item for item in suggestions if item is not None]

    def _open_automation_editor(self) -> None:
        try:
            AutomationEditor(self.window, self.automation_service, self.commands)
        except AutomationError as exc:
            self._set_output(f"No se pudo abrir Automatismos: {exc}")

    def _open_script_availability_editor(self) -> None:
        store = getattr(self, "script_availability_store", None)
        scripts_dir = getattr(self, "python_scripts_dir", None)
        if store is None or scripts_dir is None:
            self._set_output("La configuración de scripts disponibles no está disponible.")
            return

        editor = getattr(self, "_script_availability_editor", None)
        if editor is not None:
            try:
                if editor.window.winfo_exists():
                    editor.window.deiconify()
                    editor.window.lift()
                    editor.window.focus_force()
                    return
            except tk.TclError:
                pass

        self._script_availability_editor = ScriptAvailabilityEditor(
            self.window,
            store,
            scripts_dir,
            on_changed=self._reload_python_commands,
        )

    def _reload_python_commands(self) -> None:
        if not getattr(self, "python_addons_enabled", False):
            self.status_var.set("La configuración se ha guardado; los scripts están desactivados por --no-python-addons.")
            return
        scripts_dir = getattr(self, "python_scripts_dir", None)
        store = getattr(self, "script_availability_store", None)
        if scripts_dir is None or store is None:
            return
        python_commands, python_errors = load_global_python_commands(scripts_dir, store)
        self.commands = [*getattr(self, "_base_commands", []), *python_commands]
        self.load_errors = [*getattr(self, "_static_load_errors", []), *python_errors]
        self.matcher = CommandMatcher(self.commands)
        self._suggestions = []
        self._suggestion_rows = []
        self._favorite_path_suggestion_matches = []
        self._selected_index = 0
        self._query_generation = getattr(self, "_query_generation", 0) + 1
        self._search_pending = False
        self._hide_suggestions_overlay()
        self._render_suggestions()
        self._render_initial_status()

    def _execute_automation_command(self, full_id: str, parameters: dict[str, str]):
        command = next((item for item in self.commands if item.definition.full_id == full_id), None)
        if command is None:
            raise AutomationError(f"El comando IS-OS '{full_id}' ya no está disponible.")
        if command.definition.addon_id == "automation_commands":
            raise AutomationError("Un automatismo no puede iniciar ni editar otro automatismo.")

        resolved = dict(parameters)
        missing = [
            parameter.label
            for parameter in command.definition.parameters
            if parameter.required and not resolved.get(parameter.name, "").strip()
        ]
        if missing:
            raise AutomationError(f"Faltan parámetros para {command.definition.title}: {', '.join(missing)}")
        for parameter in command.definition.parameters:
            if not parameter.is_path_like:
                continue
            value = resolved.get(parameter.name, "").strip()
            if value and not Path(value).expanduser().exists():
                favorite = self.favorite_store.best_referenced_path(value, kind=parameter.kind)
                if favorite is not None:
                    resolved[parameter.name] = favorite.path

        context = ExecutionContext(
            app_root=self.app_root,
            addon_dir=command.addon_dir,
            resource_root=getattr(self, "resource_root", self.app_root),
            favorite_paths=self.favorite_store,
            application_index=self.application_index,
            running_application_index=self.running_application_index,
            automation_service=self.automation_service,
            automation_editor=self._open_automation_editor,
            root_window=self.window,
            script_availability_editor=self._open_script_availability_editor,
            script_availability_store=getattr(self, "script_availability_store", None),
        )
        return command.handler(command.definition.command_id, resolved, f"auto {self.automation_service.running_name or ''}", context)

    def _report_automation(self, message: str) -> None:
        self.status_var.set(message)
        self._set_output(message)

    def _update_route_button(self, match: CommandMatch | None) -> None:
        context = self._path_context_for_match(match) if match is not None else None
        should_show = context is not None
        if should_show and not self._route_button_visible:
            self.route_button.pack(side=tk.RIGHT, padx=(8, 0))
            self._route_button_visible = True
        elif not should_show and self._route_button_visible:
            self.route_button.pack_forget()
            self._route_button_visible = False

    def _choose_route_for_current_command(self) -> None:
        match = self._current_match()
        context = self._path_context_for_match(match) if match is not None else None
        if context is None or match is None:
            self._set_output("El comando actual no espera una ruta.")
            return

        param, _typed_value = context
        selected = self._ask_path(param.kind, self.window)
        if not selected:
            return
        self._insert_path_value(match, selected)

    def _insert_path_value(self, match: CommandMatch, path: str) -> None:
        param = self._path_parameter_for_match(match)
        if param is None:
            return
        self._insert_parameter_value(match, param.name, path)

    def _insert_parameter_value(self, match: CommandMatch, parameter_name: str, value: str) -> None:
        param = self._parameter_for_match(match, parameter_name)
        if param is None:
            return

        quoted = _quote_value(value)
        query = self.query_var.get().strip()
        current_value = match.parameters.get(param.name, "").strip()
        if current_value and query.endswith(current_value):
            new_query = query[: -len(current_value)].rstrip() + " " + quoted
        else:
            template = match.example.replace(f"[{param.name}]", quoted, 1)
            new_query = PLACEHOLDER_RE.sub("", template)

        self.query_var.set(re.sub(r"\s+", " ", new_query).strip())
        self.entry.icursor(tk.END)
        self._refresh_suggestions()

    def _apply_suggestion_row_to_query(self, row: SuggestionRow) -> None:
        query = _query_from_suggestion_row(row)
        if not query:
            return
        self.query_var.set(query)
        self.entry.icursor(tk.END)
        self._refresh_suggestions()

    def _open_favorite_manager(self) -> None:
        manager = tk.Toplevel(self.window)
        manager.title("Rutas preferidas")
        manager.transient(self.window)
        manager.geometry("680x360")
        manager.configure(bg="#202124")
        self._bring_to_front_once(manager)

        listbox = tk.Listbox(
            manager,
            bg="#111315",
            fg="#e8eaed",
            selectbackground="#3c4043",
            selectforeground="#ffffff",
            activestyle="none",
            relief=tk.FLAT,
            highlightthickness=1,
            highlightbackground="#3c4043",
            highlightcolor="#8ab4f8",
        )
        listbox.pack(fill=tk.BOTH, expand=True, padx=10, pady=(10, 6))

        items: list[FavoritePath] = []

        def refresh() -> None:
            items.clear()
            items.extend(self.favorite_store.list())
            listbox.delete(0, tk.END)
            if not items:
                listbox.insert(tk.END, "No hay rutas preferidas guardadas.")
                return
            for item in items:
                listbox.insert(tk.END, _format_favorite(item))

        def add(kind: str) -> None:
            if self._add_favorite_from_dialog(kind, manager) is not None:
                refresh()

        def delete_selected() -> None:
            selection = listbox.curselection()
            if not selection or not items:
                return
            item = items[selection[0]]
            if self.favorite_store.delete(item.id):
                self.status_var.set(f"Ruta preferida eliminada: {item.name}")
                refresh()

        buttons = tk.Frame(manager, bg="#202124")
        buttons.pack(fill=tk.X, padx=10, pady=(0, 10))

        _make_flat_button(
            buttons,
            text="Añadir ruta",
            command=lambda: add("path"),
            bg="#3c4043",
        ).pack(side=tk.LEFT)
        _make_flat_button(
            buttons,
            text="Añadir archivo",
            command=lambda: add("file"),
            bg="#3c4043",
        ).pack(side=tk.LEFT, padx=(8, 0))
        _make_flat_button(
            buttons,
            text="Añadir directorio",
            command=lambda: add("directory"),
            bg="#3c4043",
        ).pack(side=tk.LEFT, padx=(8, 0))
        _make_flat_button(
            buttons,
            text="Eliminar",
            command=delete_selected,
            bg="#5f2b2b",
        ).pack(side=tk.RIGHT)

        refresh()

    def _add_favorite_from_dialog(self, kind: str, parent: tk.Misc) -> FavoritePath | None:
        selected = self._ask_path(kind, parent)
        if not selected:
            return None

        default_alias = _default_alias_for_path(selected)
        aliases_text = simpledialog.askstring(
            "Alias de ruta",
            "Alias separados por coma o punto y coma:",
            initialvalue=default_alias,
            parent=parent,
        )
        if aliases_text is None:
            return None

        favorite = self.favorite_store.add(selected, parse_aliases(aliases_text), kind=kind)
        self.status_var.set(f"Ruta preferida guardada: {favorite.name}")
        return favorite

    def _ask_path(self, kind: str, parent: tk.Misc) -> str:
        if kind == "directory":
            return filedialog.askdirectory(parent=parent, title="Seleccionar directorio")
        if kind == "file":
            return filedialog.askopenfilename(parent=parent, title="Seleccionar archivo")

        selected = self._ask_any_path(parent)
        if selected is not None:
            return selected

        selected_kind = self._ask_path_kind(parent)
        if not selected_kind:
            return ""
        return self._ask_path(selected_kind, parent)

    def _ask_favorite_path(self, kind: str, parent: tk.Misc) -> str:
        return self._ask_path(kind, parent)

    def _ask_any_path(self, parent: tk.Misc) -> str | None:
        if sys.platform != "darwin":
            return None

        try:
            from AppKit import NSApplication, NSModalResponseOK, NSOpenPanel
        except Exception:
            return None

        try:
            parent.update_idletasks()
            app = NSApplication.sharedApplication()
            app.activateIgnoringOtherApps_(True)

            panel = NSOpenPanel.openPanel()
            panel.setTitle_("Seleccionar ruta")
            panel.setPrompt_("Seleccionar")
            panel.setMessage_("Selecciona un archivo o un directorio.")
            panel.setCanChooseFiles_(True)
            panel.setCanChooseDirectories_(True)
            panel.setAllowsMultipleSelection_(False)
            panel.setResolvesAliases_(True)

            response = panel.runModal()
            if response != NSModalResponseOK:
                return ""

            urls = panel.URLs()
            if not urls:
                return ""
            return str(urls[0].path())
        except Exception:
            return None

    def _ask_path_kind(self, parent: tk.Misc) -> str:
        dialog = tk.Toplevel(parent)
        dialog.title("Añadir ruta")
        dialog.transient(parent)
        dialog.resizable(False, False)
        dialog.configure(bg="#202124")
        self._bring_to_front_once(dialog)

        choice = tk.StringVar(value="")
        tk.Label(
            dialog,
            text="¿Qué tipo de ruta quieres añadir?",
            bg="#202124",
            fg="#f1f3f4",
            padx=18,
            pady=14,
            font=("Arial", 12, "bold"),
        ).pack(fill=tk.X)

        buttons = tk.Frame(dialog, bg="#202124", padx=14)
        buttons.pack(fill=tk.X, pady=(0, 14))

        def choose(value: str) -> None:
            choice.set(value)
            dialog.destroy()

        _make_flat_button(
            buttons,
            text="Archivo",
            width=12,
            command=lambda: choose("file"),
            bg="#3c4043",
        ).pack(side=tk.LEFT, padx=(0, 8))
        _make_flat_button(
            buttons,
            text="Directorio",
            width=12,
            command=lambda: choose("directory"),
            bg="#3c4043",
        ).pack(side=tk.LEFT)

        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        dialog.grab_set()
        parent.wait_window(dialog)
        return choice.get()

    def _current_match(self) -> CommandMatch | None:
        if not self._suggestion_rows:
            self._refresh_suggestions()
        if not self._suggestion_rows:
            return None
        return self._suggestion_rows[min(self._selected_index, len(self._suggestion_rows) - 1)].match

    def _path_context_for_match(self, match: CommandMatch | None) -> tuple[ParameterDefinition, str] | None:
        if match is None:
            return None
        param = self._path_parameter_for_match(match)
        if param is None:
            return None
        return param, match.parameters.get(param.name, "").strip()

    def _path_parameter_for_match(self, match: CommandMatch) -> ParameterDefinition | None:
        for param in match.command.definition.parameters:
            if param.is_path_like:
                return param
        return None

    def _parameter_for_match(self, match: CommandMatch, parameter_name: str) -> ParameterDefinition | None:
        for param in match.command.definition.parameters:
            if param.name == parameter_name:
                return param
        return None

    def _set_minimized(self, minimized: bool) -> None:
        self._minimized = minimized
        if minimized:
            self._hide_suggestions_overlay()
            self.body.pack_forget()
            self.window.geometry("220x32")
        else:
            self.body.pack(fill=tk.BOTH, expand=True)
            self.window.geometry("760x420")
            if self.query_var.get().strip() and self._suggestion_rows:
                self._render_suggestions()

    def _center_if_needed(self) -> None:
        self.window.update_idletasks()
        if self._positioned_once:
            return

        width = 760
        height = 420
        screen_width = self.window.winfo_screenwidth()
        x = max(20, (screen_width - width) // 2)
        self.window.geometry(f"{width}x{height}+{x}+90")
        self._positioned_once = True

    def _bring_to_front_once(self, window: tk.Toplevel) -> None:
        window.attributes("-topmost", True)
        window.lift()
        window.focus_force()

        def release_topmost() -> None:
            try:
                window.attributes("-topmost", False)
            except tk.TclError:
                pass

        self.root.after(700, release_topmost)

    def _poll_trigger_queue(self) -> None:
        try:
            while True:
                self.trigger_queue.get_nowait()
                self.toggle_visibility(bring_to_front=True)
        except queue.Empty:
            pass
        self.root.after(80, self._poll_trigger_queue)

    def _start_drag(self, event) -> None:
        self._drag_start = (event.x_root - self.window.winfo_x(), event.y_root - self.window.winfo_y())

    def _drag(self, event) -> None:
        if self._drag_start is None:
            return
        dx, dy = self._drag_start
        self.window.geometry(f"+{event.x_root - dx}+{event.y_root - dy}")


def _format_parameters(parameters: dict[str, str]) -> str:
    if not parameters:
        return ""
    return ", ".join(f"{key}={value}" for key, value in parameters.items())


def _format_suggestion_row_text(row: SuggestionRow) -> str:
    params = _format_parameters(row.parameters)
    text = (
        f"{_command_label_from_example(row.match.example, row.match.command.definition.title)}  "
        f"{row.display_score:.0%}"
    )
    if params:
        text += f"  {params}"
    if row.addon_suggestion is not None and row.addon_suggestion.label not in params:
        text += f"  {row.addon_suggestion.label}"
    return text


def _command_label_from_example(example: str, fallback: str = "") -> str:
    label = example.split("[", 1)[0].strip() or fallback
    return label[:1].upper() + label[1:] if label else ""


def _query_from_suggestion_row(row: SuggestionRow) -> str:
    query = row.match.example
    for parameter in row.match.command.definition.parameters:
        placeholder = f"[{parameter.name}]"
        value = row.parameters.get(parameter.name, "").strip()
        if not value:
            continue
        query = query.replace(placeholder, _quote_value(value), 1)
    query = PLACEHOLDER_RE.sub("", query)
    return re.sub(r"\s+", " ", query).strip()


def _path_kind_from_query(query: str) -> str:
    normalized = query.lower()
    if "directorio" in normalized or "carpeta" in normalized:
        return "directory"
    if "archivo" in normalized or "fichero" in normalized:
        return "file"
    return "any"


def _make_flat_button(
    parent: tk.Misc,
    text: str,
    command,
    width: int = 0,
    bg: str = "#303134",
    fg: str = "#f1f3f4",
    hover_bg: str = "#4a4d50",
) -> tk.Label:
    button = tk.Label(
        parent,
        text=text,
        width=width,
        bg=bg,
        fg=fg,
        padx=6,
        pady=4,
        cursor="hand2",
        font=("Arial", 10),
    )
    button.bind("<Button-1>", lambda _event: command())
    button.bind("<Return>", lambda _event: command())
    button.bind("<Enter>", lambda _event: button.configure(bg=hover_bg))
    button.bind("<Leave>", lambda _event: button.configure(bg=bg))
    return button


def _default_alias_for_path(value: str) -> str:
    path = Path(value)
    if path.is_file():
        return path.stem
    return path.name or str(path)


def _quote_value(value: str) -> str:
    if re.search(r"\s", value):
        return f'"{value}"'
    return value


def _coerce_parameter_suggestion(value) -> ParameterSuggestion | None:
    if isinstance(value, ParameterSuggestion):
        return value
    if not isinstance(value, dict):
        return None
    parameter = str(value.get("parameter") or "").strip()
    suggestion_value = str(value.get("value") or "").strip()
    label = str(value.get("label") or suggestion_value).strip()
    if not parameter or not suggestion_value or not label:
        return None
    try:
        score = float(value.get("score", 1.0))
    except (TypeError, ValueError):
        score = 1.0
    return ParameterSuggestion(
        parameter=parameter,
        value=suggestion_value,
        label=label,
        description=str(value.get("description") or ""),
        score=max(0.0, min(score, 1.0)),
    )


def _format_favorite(item: FavoritePath) -> str:
    aliases = ", ".join(item.aliases)
    marker = "directorio" if item.kind == "directory" else "archivo" if item.kind == "file" else "ruta"
    return f"{aliases} [{marker}] -> {item.path}"
