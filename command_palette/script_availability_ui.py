"""Tk window used to create and edit Python-script availability profiles."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import tkinter as tk
from tkinter import messagebox, ttk
from typing import Callable

from .global_python import discover_python_scripts, humanize_name
from .script_availability import ScriptAvailabilityError, ScriptAvailabilityStore, ScriptProfile


WINDOW_BG = "#202124"
PANEL_BG = "#292a2d"
INPUT_BG = "#111315"
TEXT = "#e8eaed"
MUTED = "#bdc1c6"
ACCENT = "#8ab4f8"


@dataclass(frozen=True)
class AvailableScript:
    relative_path: str
    label: str
    category: str


class ScriptAvailabilityEditor:
    """Create, load, edit and activate named lists of available scripts."""

    def __init__(
        self,
        parent: tk.Misc,
        store: ScriptAvailabilityStore,
        scripts_root: Path,
        on_changed: Callable[[], None] | None = None,
    ) -> None:
        self.parent = parent
        self.store = store
        self.scripts_root = scripts_root.expanduser().resolve()
        self.on_changed = on_changed
        self.window = tk.Toplevel(parent)
        self.window.title("Scripts disponibles")
        self.window.geometry("920x720")
        self.window.minsize(760, 520)
        self.window.configure(bg=WINDOW_BG)
        self.window.transient(parent)
        self.window.protocol("WM_DELETE_WINDOW", self.close)

        self.profile_var = tk.StringVar()
        self.name_var = tk.StringVar()
        self.description_var = tk.StringVar()
        self.filter_var = tk.StringVar()
        self.summary_var = tk.StringVar()
        self.status_var = tk.StringVar()
        self.active_var = tk.StringVar()
        self.script_vars: dict[str, tk.BooleanVar] = {}
        self._loaded_profile_name: str | None = None
        self._dirty = False
        self._scripts = self._read_available_scripts()

        self._build_ui()
        self.filter_var.trace_add("write", lambda *_args: self._render_script_rows())
        self._load_initial_profile()
        self.window.after(80, self._bring_to_front)

    def close(self) -> None:
        try:
            self.window.destroy()
        except tk.TclError:
            pass

    def _build_ui(self) -> None:
        self.window.grid_columnconfigure(0, weight=1)
        self.window.grid_rowconfigure(3, weight=0)

        header = tk.Frame(self.window, bg=WINDOW_BG, padx=22, pady=16)
        header.grid(row=0, column=0, sticky="ew")
        tk.Label(
            header,
            text="Scripts disponibles",
            bg=WINDOW_BG,
            fg=TEXT,
            font=("Arial", 20, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            header,
            text=(
                "Configura qué scripts Python se convierten en comandos de IS-OS. "
                "Los scripts no marcados no se recorren ni se cargan al iniciar."
            ),
            bg=WINDOW_BG,
            fg=MUTED,
            anchor="w",
            justify=tk.LEFT,
            wraplength=850,
        ).pack(fill=tk.X, pady=(5, 0))

        profile_bar = tk.Frame(self.window, bg=PANEL_BG, padx=12, pady=10)
        profile_bar.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 8))
        profile_bar.grid_columnconfigure(1, weight=1)
        tk.Label(profile_bar, text="Configuración", bg=PANEL_BG, fg=TEXT).grid(
            row=0, column=0, sticky="w", padx=(0, 8)
        )
        self.profile_combo = ttk.Combobox(
            profile_bar,
            textvariable=self.profile_var,
            state="readonly",
            width=28,
        )
        self.profile_combo.grid(row=0, column=1, sticky="ew")
        self.profile_combo.bind("<<ComboboxSelected>>", lambda _event: self._load_selected_profile())
        self._button(profile_bar, "Cargar", self._load_selected_profile).grid(row=0, column=2, padx=(8, 0))
        self._button(profile_bar, "Nueva", self._new_profile).grid(row=0, column=3, padx=(8, 0))
        tk.Label(
            profile_bar,
            textvariable=self.active_var,
            bg=PANEL_BG,
            fg=ACCENT,
            anchor="w",
        ).grid(row=1, column=0, columnspan=4, sticky="w", pady=(8, 0))

        details = tk.Frame(self.window, bg=WINDOW_BG, padx=18)
        details.grid(row=2, column=0, sticky="ew", pady=(0, 8))
        details.grid_columnconfigure(1, weight=1)
        tk.Label(details, text="Nombre", bg=WINDOW_BG, fg=TEXT).grid(row=0, column=0, sticky="w", padx=(0, 8))
        name_entry = tk.Entry(
            details,
            textvariable=self.name_var,
            bg=INPUT_BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief=tk.FLAT,
        )
        name_entry.grid(row=0, column=1, sticky="ew", pady=2)
        tk.Label(details, text="Descripción", bg=WINDOW_BG, fg=TEXT).grid(
            row=1, column=0, sticky="w", padx=(0, 8)
        )
        tk.Entry(
            details,
            textvariable=self.description_var,
            bg=INPUT_BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief=tk.FLAT,
        ).grid(row=1, column=1, sticky="ew", pady=2)
        self.name_var.trace_add("write", lambda *_args: self._mark_dirty())
        self.description_var.trace_add("write", lambda *_args: self._mark_dirty())

        toolbar = tk.Frame(self.window, bg=WINDOW_BG, padx=18)
        toolbar.grid(row=3, column=0, sticky="new", pady=(0, 6))
        toolbar.grid_columnconfigure(1, weight=1)
        tk.Label(toolbar, text="Filtrar", bg=WINDOW_BG, fg=TEXT).grid(row=0, column=0, padx=(0, 8))
        tk.Entry(
            toolbar,
            textvariable=self.filter_var,
            bg=INPUT_BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief=tk.FLAT,
        ).grid(row=0, column=1, sticky="ew")
        self._button(toolbar, "Activar todos", self._enable_all).grid(row=0, column=2, padx=(8, 0))
        self._button(toolbar, "Desactivar todos", self._disable_all).grid(row=0, column=3, padx=(8, 0))
        tk.Label(toolbar, textvariable=self.summary_var, bg=WINDOW_BG, fg=MUTED, anchor="w").grid(
            row=1, column=0, columnspan=4, sticky="w", pady=(6, 0)
        )

        scripts_shell = tk.Frame(self.window, bg=PANEL_BG, padx=8, pady=8)
        scripts_shell.grid(row=4, column=0, sticky="nsew", padx=18, pady=(0, 8))
        self.window.grid_rowconfigure(4, weight=1)
        scripts_shell.grid_columnconfigure(0, weight=1)
        scripts_shell.grid_rowconfigure(0, weight=1)
        self.canvas = tk.Canvas(scripts_shell, bg=PANEL_BG, highlightthickness=0)
        scrollbar = ttk.Scrollbar(scripts_shell, orient=tk.VERTICAL, command=self.canvas.yview)
        self.scripts_frame = tk.Frame(self.canvas, bg=PANEL_BG)
        self.scripts_window_id = self.canvas.create_window((0, 0), window=self.scripts_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=scrollbar.set)
        self.scripts_frame.bind(
            "<Configure>",
            lambda _event: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )
        self.canvas.bind(
            "<Configure>",
            lambda event: self.canvas.itemconfigure(self.scripts_window_id, width=event.width),
        )
        self.canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        footer = tk.Frame(self.window, bg=WINDOW_BG, padx=18)
        footer.grid(row=5, column=0, sticky="ew", pady=(0, 12))
        self._button(footer, "Guardar", self._save).pack(side=tk.LEFT)
        self._button(footer, "Guardar y activar", self._save_and_activate, accent=True).pack(
            side=tk.LEFT, padx=(8, 0)
        )
        self._button(footer, "Activar configuración", self._activate).pack(side=tk.LEFT, padx=(8, 0))
        self._button(footer, "Eliminar", self._delete).pack(side=tk.LEFT, padx=(8, 0))
        self._button(footer, "Cerrar", self.close).pack(side=tk.RIGHT)
        tk.Label(footer, textvariable=self.status_var, bg=WINDOW_BG, fg=MUTED, anchor="w").pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=(16, 8)
        )

    def _button(
        self,
        parent: tk.Misc,
        text: str,
        command: Callable[[], None],
        *,
        accent: bool = False,
    ) -> tk.Label:
        """Use a Label as a button because macOS themes override tk.Button colors."""
        background = "#355c7d" if accent else "#3c4043"
        hover_background = "#477a9f" if accent else "#5f6368"
        button = tk.Label(
            parent,
            text=text,
            bg=background,
            fg=TEXT,
            padx=9,
            pady=4,
            cursor="hand2",
            takefocus=True,
        )
        button.bind("<Button-1>", lambda _event: command())
        button.bind("<Return>", lambda _event: command())
        button.bind("<space>", lambda _event: command())
        button.bind("<Enter>", lambda _event: button.configure(bg=hover_background))
        button.bind("<Leave>", lambda _event: button.configure(bg=background))
        button.bind(
            "<FocusIn>",
            lambda _event: button.configure(highlightthickness=1, highlightbackground=ACCENT),
        )
        button.bind("<FocusOut>", lambda _event: button.configure(highlightthickness=0))
        return button

    def _read_available_scripts(self) -> list[AvailableScript]:
        try:
            paths = discover_python_scripts(self.scripts_root)
        except OSError as exc:
            self.status_var.set(f"No se pudieron leer los scripts: {exc}")
            return []
        entries: list[AvailableScript] = []
        for path in paths:
            relative = path.relative_to(self.scripts_root).as_posix()
            category = humanize_name(" ".join(path.relative_to(self.scripts_root).parent.parts))
            label = humanize_name(path.stem)
            entries.append(AvailableScript(relative, label, category))
        return entries

    def _load_initial_profile(self) -> None:
        try:
            profiles = self.store.list_profiles()
        except ScriptAvailabilityError as exc:
            self.status_var.set(str(exc))
            profiles = []
        if profiles:
            active = self.store.active_profile()
            self._set_profile_values(active or profiles[0])
            self._refresh_profile_combo(profiles, self._loaded_profile_name)
            return

        self._new_profile(initial=True)
        self.status_var.set("No había configuraciones. Se ha preparado una nueva con todos los scripts activos.")

    def _refresh_profile_combo(self, profiles: list[ScriptProfile] | None = None, selected: str | None = None) -> None:
        if profiles is None:
            try:
                profiles = self.store.list_profiles()
            except ScriptAvailabilityError:
                profiles = []
        names = [profile.name for profile in profiles]
        self.profile_combo.configure(values=names)
        choice = selected or self._loaded_profile_name or (names[0] if names else "")
        self.profile_var.set(choice)
        try:
            active_name = self.store.active_profile_name()
        except ScriptAvailabilityError:
            active_name = None
        self.active_var.set(
            f"Activa al iniciar: {active_name}" if active_name else "No hay una configuración activa"
        )

    def _load_selected_profile(self) -> None:
        name = self.profile_var.get().strip()
        if not name:
            return
        try:
            profile = self.store.get(name)
            if profile is None:
                raise ScriptAvailabilityError(f"No existe la configuración '{name}'.")
            self._set_profile_values(profile)
            self.status_var.set(f"Configuración cargada: {profile.name}.")
        except ScriptAvailabilityError as exc:
            self.status_var.set(str(exc))

    def _set_profile_values(self, profile: ScriptProfile) -> None:
        self._loaded_profile_name = profile.name
        self.profile_var.set(profile.name)
        self.name_var.set(profile.name)
        self.description_var.set(profile.description)
        for entry in self._scripts:
            variable = self.script_vars.setdefault(entry.relative_path, tk.BooleanVar())
            variable.set(bool(profile.scripts.get(entry.relative_path, False)))
        self._dirty = False
        self._render_script_rows()
        self._refresh_profile_combo(selected=profile.name)

    def _new_profile(self, initial: bool = False) -> None:
        try:
            existing = {profile.name.casefold() for profile in self.store.list_profiles()}
        except ScriptAvailabilityError:
            existing = set()
        base = "Principal" if initial else "Nueva configuración"
        name = base
        suffix = 2
        while name.casefold() in existing:
            name = f"{base} {suffix}"
            suffix += 1
        self._loaded_profile_name = None
        self.profile_var.set("")
        self.name_var.set(name)
        self.description_var.set("")
        for entry in self._scripts:
            variable = self.script_vars.setdefault(entry.relative_path, tk.BooleanVar())
            variable.set(initial)
        self._dirty = True
        self._render_script_rows()
        self._refresh_profile_combo()
        if not initial:
            self.status_var.set("Nueva configuración preparada. Marca los scripts que quieras utilizar.")

    def _render_script_rows(self) -> None:
        for child in self.scripts_frame.winfo_children():
            child.destroy()
        query = self.filter_var.get().strip().casefold()
        visible = [
            entry
            for entry in self._scripts
            if not query
            or query in entry.relative_path.casefold()
            or query in entry.label.casefold()
            or query in entry.category.casefold()
        ]
        previous_category = None
        row = 0
        for entry in visible:
            if entry.category != previous_category:
                tk.Label(
                    self.scripts_frame,
                    text=entry.category,
                    bg=PANEL_BG,
                    fg=ACCENT,
                    font=("Arial", 10, "bold"),
                    anchor="w",
                    padx=6,
                    pady=(8, 3),
                ).grid(row=row, column=0, sticky="ew")
                row += 1
                previous_category = entry.category
            variable = self.script_vars.setdefault(entry.relative_path, tk.BooleanVar())
            check = tk.Checkbutton(
                self.scripts_frame,
                text=f"{entry.label}   ·   {entry.relative_path}",
                variable=variable,
                command=self._mark_dirty_and_refresh,
                bg=PANEL_BG,
                fg=TEXT,
                activebackground=PANEL_BG,
                activeforeground=TEXT,
                selectcolor=INPUT_BG,
                anchor="w",
                padx=6,
                pady=3,
            )
            check.grid(row=row, column=0, sticky="ew")
            row += 1
        self.scripts_frame.grid_columnconfigure(0, weight=1)
        if not visible:
            tk.Label(
                self.scripts_frame,
                text="No hay scripts que coincidan con el filtro.",
                bg=PANEL_BG,
                fg=MUTED,
                anchor="w",
                padx=6,
                pady=12,
            ).grid(row=0, column=0, sticky="ew")
        self._refresh_summary()

    def _refresh_summary(self) -> None:
        total = len(self._scripts)
        enabled = sum(
            1
            for entry in self._scripts
            if entry.relative_path in self.script_vars and self.script_vars[entry.relative_path].get()
        )
        self.summary_var.set(f"{enabled} activos de {total} scripts disponibles · Los cambios sin guardar no se aplican.")

    def _mark_dirty(self) -> None:
        self._dirty = True

    def _mark_dirty_and_refresh(self) -> None:
        self._dirty = True
        self._refresh_summary()

    def _enable_all(self) -> None:
        for entry in self._scripts:
            self.script_vars.setdefault(entry.relative_path, tk.BooleanVar()).set(True)
        self._mark_dirty_and_refresh()
        self._render_script_rows()

    def _disable_all(self) -> None:
        for entry in self._scripts:
            self.script_vars.setdefault(entry.relative_path, tk.BooleanVar()).set(False)
        self._mark_dirty_and_refresh()
        self._render_script_rows()

    def _save(self) -> None:
        self._save_profile(activate=False)

    def _save_and_activate(self) -> None:
        self._save_profile(activate=True)

    def _save_profile(self, *, activate: bool) -> None:
        previous_name = self._loaded_profile_name
        name = self.name_var.get().strip()
        scripts = {
            entry.relative_path: self.script_vars.setdefault(entry.relative_path, tk.BooleanVar()).get()
            for entry in self._scripts
        }
        try:
            active_name = self.store.active_profile_name()
            was_active = bool(
                previous_name
                and active_name
                and previous_name.casefold() == active_name.casefold()
            )
            profile = self.store.save_profile(
                name,
                scripts,
                description=self.description_var.get(),
                activate=activate or was_active,
            )
            if previous_name and previous_name.casefold() != profile.name.casefold():
                self.store.delete(previous_name)
                if activate or was_active:
                    self.store.set_active(profile.name)
            became_active = self.store.active_profile_name() == profile.name
            self._set_profile_values(profile)
            self._dirty = False
            self._refresh_profile_combo(selected=profile.name)
            self.status_var.set(
                f"Configuración guardada: {profile.name}."
                + (" Se ha establecido como activa." if activate or was_active or became_active else "")
            )
            if activate or was_active or became_active:
                self._notify_changed()
        except ScriptAvailabilityError as exc:
            messagebox.showerror("Scripts disponibles", str(exc), parent=self.window)

    def _activate(self) -> None:
        name = self._loaded_profile_name or self.name_var.get().strip()
        if not name:
            self.status_var.set("Guarda primero la configuración que quieras activar.")
            return
        try:
            profile = self.store.set_active(name)
            self._refresh_profile_combo(selected=profile.name)
            self.active_var.set(f"Activa al iniciar: {profile.name}")
            self.status_var.set(f"Configuración activa: {profile.name}.")
            self._notify_changed()
        except ScriptAvailabilityError as exc:
            self.status_var.set(str(exc))

    def _delete(self) -> None:
        name = self._loaded_profile_name or self.profile_var.get().strip()
        if not name:
            return
        if not messagebox.askyesno(
            "Eliminar configuración",
            f"¿Eliminar la configuración '{name}'?",
            parent=self.window,
        ):
            return
        try:
            if not self.store.delete(name):
                self.status_var.set(f"No existe la configuración '{name}'.")
                return
            self._loaded_profile_name = None
            profiles = self.store.list_profiles()
            if profiles:
                self._set_profile_values(self.store.active_profile() or profiles[0])
            else:
                self._new_profile()
            self._refresh_profile_combo()
            self.status_var.set(f"Configuración eliminada: {name}.")
            self._notify_changed()
        except ScriptAvailabilityError as exc:
            self.status_var.set(str(exc))

    def _notify_changed(self) -> None:
        if self.on_changed is None:
            return
        try:
            self.on_changed()
        except Exception as exc:
            self.status_var.set(f"Configuración guardada, pero no se pudo recargar IS-OS: {exc}")

    def _bring_to_front(self) -> None:
        try:
            self.window.lift()
            self.window.focus_force()
        except tk.TclError:
            pass
