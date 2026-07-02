from __future__ import annotations

from dataclasses import dataclass
import queue
import re
import sys
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, simpledialog, ttk

from .applications import ApplicationIndex, RunningApplicationIndex
from .favorites import FavoritePath, FavoritePathStore, parse_aliases
from .matcher import CommandMatcher
from .models import CommandMatch, ExecutionContext, LoadedCommand, ParameterDefinition, ParameterSuggestion


PLACEHOLDER_RE = re.compile(r"\[([A-Za-z_][A-Za-z0-9_]*)\]")


@dataclass(frozen=True)
class SuggestionRow:
    match: CommandMatch
    parameters: dict[str, str]
    display_score: float
    addon_suggestion: ParameterSuggestion | None = None


class FloatingCommandWindow:
    def __init__(
        self,
        root: tk.Tk,
        app_root: Path,
        commands: list[LoadedCommand],
        load_errors: list[str],
        trigger_queue: "queue.Queue[None]",
        favorite_store: FavoritePathStore,
        application_index: ApplicationIndex,
        running_application_index: RunningApplicationIndex,
    ) -> None:
        self.root = root
        self.app_root = app_root
        self.commands = commands
        self.load_errors = load_errors
        self.trigger_queue = trigger_queue
        self.favorite_store = favorite_store
        self.application_index = application_index
        self.running_application_index = running_application_index
        self.matcher = CommandMatcher(commands)

        self.window = tk.Toplevel(root)
        self.window.withdraw()
        self.window.title("Comandos")
        self.window.resizable(False, False)
        self.window.protocol("WM_DELETE_WINDOW", self.hide)

        self.query_var = tk.StringVar()
        self.status_var = tk.StringVar()
        self._debounce_after_id: str | None = None
        self._suggestions: list[CommandMatch] = []
        self._suggestion_rows: list[SuggestionRow] = []
        self._selected_index = 0
        self._minimized = False
        self._drag_start: tuple[int, int] | None = None
        self._route_button_visible = False
        self._positioned_once = False

        self._build_ui()
        self._bind_events()
        self._poll_trigger_queue()
        self._render_initial_status()

    def show(self, bring_to_front: bool = False) -> None:
        self._set_minimized(False)
        self._center_if_needed()
        self.window.deiconify()
        if bring_to_front:
            self._bring_to_front_once(self.window)
        self.entry.focus_set()

    def hide(self) -> None:
        self.window.withdraw()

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

        self.suggestions_frame = tk.Frame(self.body, bg="#202124")
        self.suggestions_frame.pack(fill=tk.X, pady=(8, 0))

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

    def _on_query_change(self, *_args) -> None:
        if self._debounce_after_id is not None:
            self.root.after_cancel(self._debounce_after_id)
        self._debounce_after_id = self.root.after(500, self._refresh_suggestions)

    def _refresh_suggestions(self) -> None:
        self._debounce_after_id = None
        self._suggestions = self.matcher.search(self.query_var.get())
        self._suggestion_rows = self._build_suggestion_rows(self._suggestions)
        self._selected_index = 0
        self._render_suggestions()

    def _render_suggestions(self) -> None:
        for child in self.suggestions_frame.winfo_children():
            child.destroy()

        if not self.query_var.get().strip():
            self._update_route_button(None)
            self._render_initial_status()
            return

        if not self._suggestion_rows:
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
            )
            row.pack(fill=tk.X, pady=1)
            row.bind("<Button-1>", lambda _event, i=index: self._select_and_execute(i))

        self._render_favorite_path_suggestions(best)

    def _execute_selected(self, _event=None) -> str:
        if not self._suggestion_rows:
            self._refresh_suggestions()
        if not self._suggestion_rows:
            self._set_output("No hay ningun comando suficientemente parecido.")
            return "break"

        row = self._suggestion_rows[self._selected_index]
        match = row.match
        if match.score < 0.45:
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
            favorite_paths=self.favorite_store,
            application_index=self.application_index,
            running_application_index=self.running_application_index,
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
        self._render_initial_status()
        self._clear_query_after_execution()
        return "break"

    def _select_and_execute(self, index: int) -> None:
        self._selected_index = index
        self._render_suggestions()
        self._execute_selected()

    def _accept_first_suggestion(self, _event=None) -> str:
        if not self._suggestion_rows:
            self._refresh_suggestions()
        if not self._suggestion_rows:
            return "break"

        self._apply_suggestion_row_to_query(self._suggestion_rows[0])
        self._selected_index = 0
        return "break"

    def _move_selection_down(self, _event=None) -> str:
        if self._suggestion_rows:
            self._selected_index = min(len(self._suggestion_rows) - 1, self._selected_index + 1)
            self._render_suggestions()
        return "break"

    def _move_selection_up(self, _event=None) -> str:
        if self._suggestion_rows:
            self._selected_index = max(0, self._selected_index - 1)
            self._render_suggestions()
        return "break"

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
        self._render_initial_status()
        self._clear_query_after_execution()

    def _clear_query_after_execution(self) -> None:
        if self._debounce_after_id is not None:
            self.root.after_cancel(self._debounce_after_id)
            self._debounce_after_id = None
        self.query_var.set("")
        self._suggestions = []
        self._suggestion_rows = []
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
            favorite = self.favorite_store.best_match(raw_value, kind=param.kind)
            if favorite is not None:
                parameters[param.name] = favorite.favorite.path
        return parameters

    def _build_suggestion_rows(self, matches: list[CommandMatch]) -> list[SuggestionRow]:
        rows: list[SuggestionRow] = []
        for match in matches:
            addon_suggestions = self._addon_parameter_suggestions(match)
            if addon_suggestions:
                for suggestion in addon_suggestions[:4]:
                    parameters = dict(match.parameters)
                    parameters[suggestion.parameter] = suggestion.value
                    rows.append(
                        SuggestionRow(
                            match=match,
                            parameters=parameters,
                            display_score=min(1.0, max(match.score, suggestion.score)),
                            addon_suggestion=suggestion,
                        )
                    )
                continue
            rows.append(
                SuggestionRow(
                    match=match,
                    parameters=dict(match.parameters),
                    display_score=match.score,
                )
            )
        return rows[:8]

    def _render_favorite_path_suggestions(self, match: CommandMatch) -> None:
        context = self._path_context_for_match(match)
        if context is None:
            return

        param, typed_value = context
        min_score = 0.0 if not typed_value.strip() else 0.35
        favorites = self.favorite_store.match(typed_value, kind=param.kind, limit=4, min_score=min_score)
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
                text=f"{favorite_match.favorite.name} -> {favorite_match.favorite.path}  {favorite_match.score:.0%}",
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
                command=lambda item=favorite_match.favorite, m=match: self._insert_path_value(m, item.path),
                bg="#3c4043",
            )
            use_button.pack(side=tk.RIGHT, padx=(4, 0))

    def _addon_parameter_suggestions(self, match: CommandMatch) -> list[ParameterSuggestion]:
        suggester = match.command.suggester
        if suggester is None:
            return []

        context = ExecutionContext(
            app_root=self.app_root,
            addon_dir=match.command.addon_dir,
            favorite_paths=self.favorite_store,
            application_index=self.application_index,
            running_application_index=self.running_application_index,
        )
        try:
            raw_suggestions = suggester(
                match.command.definition.command_id,
                dict(match.parameters),
                self.query_var.get(),
                context,
            )
        except Exception as exc:
            self.status_var.set(f"No se pudieron cargar sugerencias del addon: {exc}")
            return []

        suggestions = [_coerce_parameter_suggestion(item) for item in raw_suggestions or []]
        return [item for item in suggestions if item is not None]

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
            activestyle="none",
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

        buttons = tk.Frame(dialog, bg="#202124", padx=14, pady=(0, 14))
        buttons.pack(fill=tk.X)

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
            self.body.pack_forget()
            self.window.geometry("220x32")
        else:
            self.body.pack(fill=tk.BOTH, expand=True)
            self.window.geometry("760x420")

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
                self.show(bring_to_front=True)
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
