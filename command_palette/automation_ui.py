from __future__ import annotations

import tkinter as tk
from tkinter import messagebox, ttk
from typing import Any, Callable

from .automation import ACTION_LABELS, Automation, AutomationError, AutomationService, automation_from_values, step_summary
from .knowledge_base import KnowledgeImageStore
from .models import LoadedCommand


class AutomationEditor:
    def __init__(self, parent: tk.Misc, service: AutomationService, commands: list[LoadedCommand]) -> None:
        self.parent = parent
        self.service = service
        self.commands = [item for item in commands if item.definition.addon_id != "automation_commands"]
        self.window = tk.Toplevel(parent)
        self.window.title("Automatismos")
        self.window.geometry("960x650")
        self.window.minsize(820, 540)
        self.window.transient(parent)
        self.window.configure(bg="#202124")
        self.window.protocol("WM_DELETE_WINDOW", self.window.destroy)

        self.name_var = tk.StringVar()
        self.description_var = tk.StringVar()
        self.delay_var = tk.StringVar(value="2")
        self.action_type_var = tk.StringVar(value="wait")
        self.status_var = tk.StringVar(value="Crea una lista de acciones y guarda el automatismo.")
        self.steps: list[dict[str, Any]] = []
        self.selected_step: int | None = None
        self.field_vars: dict[str, tk.StringVar] = {}
        self.command_map = {self._command_label(item): item for item in self.commands}
        self.command_choice_var = tk.StringVar()
        self.knowledge_store = KnowledgeImageStore(self.service.store.path.parent / "knowledge_base")

        self._build()
        self._refresh_automation_choices()
        self._render_action_fields()
        self.window.grab_set()
        self.window.lift()
        self.window.focus_force()

    def _build(self) -> None:
        header = tk.Frame(self.window, bg="#202124", padx=14, pady=12)
        header.pack(fill=tk.X)
        tk.Label(header, text="Automatismos", bg="#202124", fg="#f1f3f4", font=("Arial", 15, "bold")).pack(side=tk.LEFT)
        _button(header, "Cancelar ejecución", self._cancel_run, bg="#5f2b2b").pack(side=tk.RIGHT)
        _button(header, "Ejecutar", self._run, bg="#1f6f43").pack(side=tk.RIGHT, padx=(0, 8))
        _button(header, "Eliminar", self._delete, bg="#5f2b2b").pack(side=tk.RIGHT, padx=(0, 8))
        _button(header, "Guardar", self._save, bg="#3c4043").pack(side=tk.RIGHT, padx=(0, 8))
        _button(header, "Nuevo", self._new).pack(side=tk.RIGHT, padx=(0, 8))

        details = tk.Frame(self.window, bg="#202124", padx=14)
        details.pack(fill=tk.X)
        _label(details, "Automatismo").grid(row=0, column=0, sticky="w", pady=4)
        self.automation_choice = ttk.Combobox(details, textvariable=self.name_var, state="normal", width=28)
        self.automation_choice.grid(row=0, column=1, sticky="ew", padx=(8, 16), pady=4)
        self.automation_choice.bind("<<ComboboxSelected>>", self._load_selected)
        _label(details, "Pausa inicial (s)").grid(row=0, column=2, sticky="w", pady=4)
        ttk.Entry(details, textvariable=self.delay_var, width=8).grid(row=0, column=3, sticky="w", padx=(8, 0), pady=4)
        _label(details, "Descripción").grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(details, textvariable=self.description_var).grid(row=1, column=1, columnspan=3, sticky="ew", padx=(8, 0), pady=4)
        details.columnconfigure(1, weight=1)
        details.columnconfigure(3, weight=1)

        content = tk.PanedWindow(self.window, orient=tk.HORIZONTAL, bg="#202124", sashwidth=6)
        content.pack(fill=tk.BOTH, expand=True, padx=14, pady=(10, 8))
        left = tk.Frame(content, bg="#202124")
        right = tk.Frame(content, bg="#202124")
        content.add(left, minsize=380)
        content.add(right, minsize=380)

        tk.Label(left, text="Acciones", bg="#202124", fg="#f1f3f4", font=("Arial", 11, "bold")).pack(anchor="w")
        self.tree = ttk.Treeview(left, columns=("number", "type", "detail"), show="headings", height=18)
        self.tree.heading("number", text="#")
        self.tree.heading("type", text="Acción")
        self.tree.heading("detail", text="Parámetros")
        self.tree.column("number", width=38, anchor="center", stretch=False)
        self.tree.column("type", width=135, stretch=False)
        self.tree.column("detail", width=240)
        self.tree.pack(fill=tk.BOTH, expand=True, pady=(6, 8))
        self.tree.bind("<<TreeviewSelect>>", self._select_step)

        sequence = tk.Frame(left, bg="#202124")
        sequence.pack(fill=tk.X)
        _button(sequence, "Subir", lambda: self._move_step(-1)).pack(side=tk.LEFT)
        _button(sequence, "Bajar", lambda: self._move_step(1)).pack(side=tk.LEFT, padx=(8, 0))
        _button(sequence, "Duplicar", self._duplicate_step).pack(side=tk.LEFT, padx=(8, 0))
        _button(sequence, "Quitar", self._remove_step, bg="#5f2b2b").pack(side=tk.RIGHT)

        tk.Label(right, text="Editor de acción", bg="#202124", fg="#f1f3f4", font=("Arial", 11, "bold")).pack(anchor="w")
        action_selector = tk.Frame(right, bg="#202124")
        action_selector.pack(fill=tk.X, pady=(6, 4))
        _label(action_selector, "Tipo").pack(side=tk.LEFT)
        self.action_type_choice = ttk.Combobox(
            action_selector,
            textvariable=self.action_type_var,
            state="readonly",
            values=list(ACTION_LABELS),
            width=25,
        )
        self.action_type_choice.pack(side=tk.LEFT, padx=(8, 0))
        self.action_type_choice.bind("<<ComboboxSelected>>", lambda _event: self._render_action_fields())
        self.fields = tk.Frame(right, bg="#202124")
        self.fields.pack(fill=tk.BOTH, expand=True, pady=(4, 8))
        editor_buttons = tk.Frame(right, bg="#202124")
        editor_buttons.pack(fill=tk.X)
        _button(editor_buttons, "Añadir acción", self._add_or_update_step, bg="#3c4043").pack(side=tk.LEFT)
        _button(editor_buttons, "Limpiar editor", self._clear_step_editor).pack(side=tk.LEFT, padx=(8, 0))

        tk.Label(
            self.window,
            textvariable=self.status_var,
            anchor="w",
            justify=tk.LEFT,
            wraplength=900,
            bg="#202124",
            fg="#bdc1c6",
            padx=14,
            pady=8,
        ).pack(fill=tk.X)

    def _refresh_automation_choices(self) -> None:
        self.automation_choice["values"] = [item.name for item in self.service.store.list()]

    def _load_selected(self, _event=None) -> None:
        automation = self.service.store.get(self.name_var.get())
        if automation is None:
            return
        self.name_var.set(automation.name)
        self.description_var.set(automation.description)
        self.delay_var.set(f"{automation.initial_delay:g}")
        self.steps = [dict(step) for step in automation.steps]
        self.selected_step = None
        self._refresh_steps()
        self._clear_step_editor()
        self.status_var.set(f"Cargado '{automation.name}'.")

    def _new(self) -> None:
        self.name_var.set("")
        self.description_var.set("")
        self.delay_var.set("2")
        self.steps = []
        self.selected_step = None
        self._refresh_steps()
        self._clear_step_editor()
        self.status_var.set("Automatismo nuevo. Define un nombre y añade acciones.")

    def _render_action_fields(self, values: dict[str, Any] | None = None) -> None:
        for child in self.fields.winfo_children():
            child.destroy()
        self.field_vars = {}
        action_type = self.action_type_var.get()
        if action_type == "wait":
            self._field("seconds", "Segundos", values, "1")
        elif action_type == "mouse_move":
            self._field("x", "Coordenada X", values, "0")
            self._field("y", "Coordenada Y", values, "0")
            self._field("duration", "Pausa tras mover (s)", values, "0")
        elif action_type == "mouse_click":
            self._field("x", "Coordenada X", values, "0")
            self._field("y", "Coordenada Y", values, "0")
            self._choice("button", "Botón", ["left", "right", "middle"], values, "left")
            self._field("clicks", "Número de clics", values, "1")
            self._field("interval", "Intervalo tras el clic (s)", values, "0")
        elif action_type == "mouse_scroll":
            self._field("dx", "Rueda horizontal", values, "0")
            self._field("dy", "Rueda vertical", values, "-3")
        elif action_type == "image_click":
            self._knowledge_image_choice(values)
            self._field("confidence", "Confianza mínima (0.1 a 1)", values, "0.5")
            self._choice("button", "Botón", ["left", "right", "middle"], values, "left")
            self._field("clicks", "Número de clics", values, "1")
            self._hint("Busca la imagen guardada en la pantalla actual y hace clic en el centro de la coincidencia.")
        elif action_type == "key":
            self._field("keys", "Teclas (separadas por comas)", values, "cmd,space")
            self._hint("Ejemplos: cmd,space · ctrl,c · enter · esc. Las teclas se pulsan a la vez.")
        elif action_type == "text":
            self._field("text", "Texto a escribir", values, "")
            self._field("interval", "Intervalo entre caracteres (s)", values, "0")
        elif action_type == "command":
            self._command_fields(values)

    def _command_fields(self, values: dict[str, Any] | None) -> None:
        row = tk.Frame(self.fields, bg="#202124")
        row.pack(fill=tk.X, pady=4)
        _label(row, "Comando IS-OS").pack(anchor="w")
        command_id = str((values or {}).get("command_id", ""))
        if command_id:
            self.command_choice_var.set(next((label for label, item in self.command_map.items() if item.definition.full_id == command_id), ""))
        else:
            self.command_choice_var.set("")
        choice = ttk.Combobox(row, textvariable=self.command_choice_var, state="readonly", values=list(self.command_map), width=48)
        choice.pack(fill=tk.X, pady=(3, 0))
        choice.bind("<<ComboboxSelected>>", lambda _event: self._render_command_parameters((values or {}).get("parameters", {})))
        self.command_parameters = tk.Frame(self.fields, bg="#202124")
        self.command_parameters.pack(fill=tk.X, pady=(8, 0))
        self._render_command_parameters((values or {}).get("parameters", {}))

    def _knowledge_image_choice(self, values: dict[str, Any] | None) -> None:
        row = tk.Frame(self.fields, bg="#202124")
        row.pack(fill=tk.X, pady=4)
        _label(row, "Imagen de conocimiento").pack(anchor="w")
        images = self.knowledge_store.list_images()
        labels = {f"{item['name']} ({item['id']})": item["id"] for item in images}
        selected_id = str((values or {}).get("image_id", ""))
        selected_label = next((label for label, image_id in labels.items() if image_id == selected_id), "")
        var = tk.StringVar(value=selected_label)
        self.field_vars["image_id"] = var
        choice = ttk.Combobox(row, textvariable=var, state="readonly", values=list(labels), width=48)
        choice.pack(fill=tk.X, pady=(3, 0))
        if not labels:
            self._hint("Aún no hay imágenes. Ejecuta 'capturar imagen' antes de crear esta acción.")
        self._knowledge_image_labels = labels

    def _render_command_parameters(self, values: dict[str, Any]) -> None:
        for child in self.command_parameters.winfo_children():
            child.destroy()
        for key in list(self.field_vars):
            if key.startswith("parameter:"):
                self.field_vars.pop(key)
        command = self.command_map.get(self.command_choice_var.get())
        if command is None:
            self._hint("Selecciona un comando existente. Sus parámetros aparecerán aquí.", self.command_parameters)
            return
        if not command.definition.parameters:
            self._hint("Este comando no necesita parámetros.", self.command_parameters)
            return
        for parameter in command.definition.parameters:
            self._field(f"parameter:{parameter.name}", parameter.label, values, "", parent=self.command_parameters)

    def _field(self, key: str, label: str, values: dict[str, Any] | None, default: str, parent: tk.Misc | None = None) -> None:
        parent = parent or self.fields
        row = tk.Frame(parent, bg="#202124")
        row.pack(fill=tk.X, pady=4)
        _label(row, label).pack(anchor="w")
        source = values or {}
        value = source.get(key, source.get(key.removeprefix("parameter:"), default))
        var = tk.StringVar(value=str(value))
        self.field_vars[key] = var
        ttk.Entry(row, textvariable=var).pack(fill=tk.X, pady=(3, 0))

    def _choice(self, key: str, label: str, options: list[str], values: dict[str, Any] | None, default: str) -> None:
        row = tk.Frame(self.fields, bg="#202124")
        row.pack(fill=tk.X, pady=4)
        _label(row, label).pack(anchor="w")
        var = tk.StringVar(value=str((values or {}).get(key, default)))
        self.field_vars[key] = var
        ttk.Combobox(row, textvariable=var, state="readonly", values=options).pack(fill=tk.X, pady=(3, 0))

    def _hint(self, text: str, parent: tk.Misc | None = None) -> None:
        tk.Label(parent or self.fields, text=text, anchor="w", justify=tk.LEFT, wraplength=380, bg="#202124", fg="#bdc1c6").pack(fill=tk.X, pady=6)

    def _add_or_update_step(self) -> None:
        try:
            step = self._draft_step()
            # Full validation also normalizes numeric fields before storing them.
            candidate = automation_from_values("validacion", "", 0, [step]).steps[0]
        except AutomationError as exc:
            self.status_var.set(str(exc))
            return
        if self.selected_step is None:
            self.steps.append(dict(candidate))
            self.selected_step = len(self.steps) - 1
            self.status_var.set("Acción añadida.")
        else:
            self.steps[self.selected_step] = dict(candidate)
            self.status_var.set("Acción actualizada.")
        self._refresh_steps()

    def _draft_step(self) -> dict[str, Any]:
        action_type = self.action_type_var.get()
        if action_type == "command":
            command = self.command_map.get(self.command_choice_var.get())
            if command is None:
                raise AutomationError("Selecciona un comando IS-OS.")
            return {
                "type": "command",
                "command_id": command.definition.full_id,
                "parameters": {key.removeprefix("parameter:"): value.get() for key, value in self.field_vars.items() if key.startswith("parameter:")},
            }
        if action_type == "image_click":
            image_id = self._knowledge_image_labels.get(self.field_vars["image_id"].get(), self.field_vars["image_id"].get())
            return {
                "type": "image_click",
                "image_id": image_id,
                "confidence": self.field_vars["confidence"].get(),
                "button": self.field_vars["button"].get(),
                "clicks": self.field_vars["clicks"].get(),
            }
        return {"type": action_type, **{key: value.get() for key, value in self.field_vars.items()}}

    def _select_step(self, _event=None) -> None:
        selection = self.tree.selection()
        if not selection:
            return
        index = int(selection[0])
        self.selected_step = index
        step = self.steps[index]
        self.action_type_var.set(step["type"])
        self._render_action_fields(step)
        self.status_var.set(f"Editando acción {index + 1}. Usa 'Actualizar acción' para conservar cambios.")

    def _clear_step_editor(self) -> None:
        self.selected_step = None
        self.tree.selection_remove(self.tree.selection())
        self.action_type_var.set("wait")
        self._render_action_fields()

    def _refresh_steps(self) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)
        for index, step in enumerate(self.steps):
            self.tree.insert("", tk.END, iid=str(index), values=(index + 1, ACTION_LABELS.get(step["type"], step["type"]), step_summary(step)))
        if self.selected_step is not None and 0 <= self.selected_step < len(self.steps):
            self.tree.selection_set(str(self.selected_step))

    def _move_step(self, offset: int) -> None:
        if self.selected_step is None:
            self.status_var.set("Selecciona una acción para moverla.")
            return
        target = self.selected_step + offset
        if target < 0 or target >= len(self.steps):
            return
        self.steps[self.selected_step], self.steps[target] = self.steps[target], self.steps[self.selected_step]
        self.selected_step = target
        self._refresh_steps()

    def _duplicate_step(self) -> None:
        if self.selected_step is None:
            self.status_var.set("Selecciona una acción para duplicarla.")
            return
        self.steps.insert(self.selected_step + 1, dict(self.steps[self.selected_step]))
        self.selected_step += 1
        self._refresh_steps()

    def _remove_step(self) -> None:
        if self.selected_step is None:
            self.status_var.set("Selecciona una acción para quitarla.")
            return
        self.steps.pop(self.selected_step)
        self.selected_step = None
        self._refresh_steps()
        self._clear_step_editor()

    def _build_automation(self) -> Automation:
        return automation_from_values(self.name_var.get(), self.description_var.get(), self.delay_var.get(), self.steps)

    def _save(self) -> Automation | None:
        try:
            automation = self.service.store.save(self._build_automation())
        except AutomationError as exc:
            self.status_var.set(str(exc))
            return None
        self.name_var.set(automation.name)
        self._refresh_automation_choices()
        self.status_var.set(f"Automatismo guardado en {self.service.store.path.name}: {automation.name}.")
        return automation

    def _run(self) -> None:
        automation = self._save()
        if automation is None:
            return
        try:
            message = self.service.run(automation)
        except AutomationError as exc:
            self.status_var.set(str(exc))
            return
        self.status_var.set(message + " Puedes cancelarlo mientras espera o entre acciones.")

    def _cancel_run(self) -> None:
        self.status_var.set(self.service.cancel())

    def _delete(self) -> None:
        name = self.name_var.get().strip()
        if not name:
            self.status_var.set("Indica el automatismo que quieres eliminar.")
            return
        if not messagebox.askyesno("Eliminar automatismo", f"¿Eliminar '{name}'?", parent=self.window):
            return
        try:
            deleted = self.service.store.delete(name)
        except AutomationError as exc:
            self.status_var.set(str(exc))
            return
        if deleted:
            self._new()
            self._refresh_automation_choices()
            self.status_var.set(f"Automatismo eliminado: {name}.")
        else:
            self.status_var.set(f"No existe el automatismo: {name}.")

    @staticmethod
    def _command_label(command: LoadedCommand) -> str:
        return f"{command.definition.title} — {command.definition.full_id}"


def _label(parent: tk.Misc, text: str) -> tk.Label:
    return tk.Label(parent, text=text, bg="#202124", fg="#e8eaed")


def _button(parent: tk.Misc, text: str, command: Callable[[], None], bg: str = "#303134") -> tk.Label:
    """A theme-independent button.

    Tk's native Button on macOS can ignore ``bg``/``fg`` when the system is in
    dark appearance, producing the white-on-white controls seen in the modal.
    A Label has deterministic colours on every Tk theme, so we give it the
    small interaction layer required of a button.
    """
    hover_bg = "#4a4d50" if bg != "#5f2b2b" else "#7a3838"
    button = tk.Label(
        parent,
        text=text,
        bg=bg,
        fg="#f1f3f4",
        activebackground=bg,
        activeforeground="#f1f3f4",
        relief=tk.FLAT,
        bd=0,
        highlightthickness=0,
        padx=10,
        pady=5,
        cursor="hand2",
        takefocus=True,
    )
    button.bind("<Button-1>", lambda _event: command())
    button.bind("<Return>", lambda _event: command())
    button.bind("<space>", lambda _event: command())
    button.bind("<Enter>", lambda _event: button.configure(bg=hover_bg, fg="#ffffff"))
    button.bind("<Leave>", lambda _event: button.configure(bg=bg, fg="#f1f3f4"))
    button.bind("<FocusIn>", lambda _event: button.configure(highlightthickness=1, highlightbackground="#8ab4f8"))
    button.bind("<FocusOut>", lambda _event: button.configure(highlightthickness=0))
    return button
