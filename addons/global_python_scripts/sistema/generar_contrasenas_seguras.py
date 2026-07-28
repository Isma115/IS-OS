#!/usr/bin/env python3
"""Genera contraseñas seguras localmente con el módulo ``secrets``."""

from __future__ import annotations

import math
from pathlib import Path
import secrets
import sys
import tkinter as tk
from tkinter import messagebox
from typing import Callable, Iterable


PROJECT_ROOT = Path(__file__).resolve().parents[3]

try:
    from addons.global_python_scripts.ui_widgets import FlatButton
except ModuleNotFoundError:  # pragma: no cover - permite ejecutar el archivo directamente
    if str(PROJECT_ROOT) not in sys.path:
        sys.path.insert(0, str(PROJECT_ROOT))
    from addons.global_python_scripts.ui_widgets import FlatButton


WINDOW_BG = "#07111f"
PANEL_BG = "#111e2f"
PANEL_ALT = "#142338"
INPUT_BG = "#0b1626"
TEXT = "#f2f7ff"
MUTED = "#a8b7ca"
ACCENT = "#31d08f"
ACCENT_HOVER = "#49dea1"
BORDER = "#263954"

LOWERCASE = "abcdefghijklmnopqrstuvwxyz"
UPPERCASE = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
DIGITS = "0123456789"
# Se evitan comillas y la barra invertida para que sea más cómodo copiarla y pegarla.
SYMBOLS = "!#$%&()*+,-./:;=?@[]^_{|}~"
AMBIGUOUS_CHARACTERS = frozenset("0O1Il|")
MIN_LENGTH = 4
MAX_LENGTH = 256
MIN_QUANTITY = 1
MAX_QUANTITY = 50


def selected_character_groups(
    *,
    include_lowercase: bool = True,
    include_uppercase: bool = True,
    include_digits: bool = True,
    include_symbols: bool = True,
    exclude_ambiguous: bool = False,
) -> tuple[str, ...]:
    """Return the selected character groups after applying safety options."""

    candidates = (
        (include_lowercase, LOWERCASE),
        (include_uppercase, UPPERCASE),
        (include_digits, DIGITS),
        (include_symbols, SYMBOLS),
    )
    groups = []
    for enabled, characters in candidates:
        if not enabled:
            continue
        if exclude_ambiguous:
            characters = "".join(character for character in characters if character not in AMBIGUOUS_CHARACTERS)
        if characters:
            groups.append(characters)
    if not groups:
        raise ValueError("Selecciona al menos un tipo de carácter.")
    return tuple(groups)


def generate_password(
    length: int,
    *,
    include_lowercase: bool = True,
    include_uppercase: bool = True,
    include_digits: bool = True,
    include_symbols: bool = True,
    exclude_ambiguous: bool = False,
) -> str:
    """Generate one password with cryptographically secure randomness.

    At least one character from every selected group is included, which makes
    the usual website requirements work without weakening the random source.
    """

    groups = selected_character_groups(
        include_lowercase=include_lowercase,
        include_uppercase=include_uppercase,
        include_digits=include_digits,
        include_symbols=include_symbols,
        exclude_ambiguous=exclude_ambiguous,
    )
    _validate_length(length, len(groups))
    return _generate_from_groups(length, groups)


def generate_passwords(
    quantity: int,
    length: int,
    *,
    include_lowercase: bool = True,
    include_uppercase: bool = True,
    include_digits: bool = True,
    include_symbols: bool = True,
    exclude_ambiguous: bool = False,
) -> list[str]:
    """Generate a bounded batch of independent secure passwords."""

    if not isinstance(quantity, int) or isinstance(quantity, bool) or not MIN_QUANTITY <= quantity <= MAX_QUANTITY:
        raise ValueError(f"La cantidad debe estar entre {MIN_QUANTITY} y {MAX_QUANTITY}.")
    groups = selected_character_groups(
        include_lowercase=include_lowercase,
        include_uppercase=include_uppercase,
        include_digits=include_digits,
        include_symbols=include_symbols,
        exclude_ambiguous=exclude_ambiguous,
    )
    _validate_length(length, len(groups))
    return [_generate_from_groups(length, groups) for _ in range(quantity)]


def estimated_entropy_bits(length: int, groups: Iterable[str]) -> float:
    """Estimate password strength from the selected character space.

    The value is an easy-to-understand approximation for the interface, not a
    stored security score.  Password generation itself always uses ``secrets``.
    """

    pool_size = sum(len(group) for group in groups)
    if length <= 0 or pool_size <= 1:
        return 0.0
    return length * math.log2(pool_size)


def strength_label(entropy_bits: float) -> str:
    """Return a short, conservative label for the estimated strength."""

    if entropy_bits < 40:
        return "Básica"
    if entropy_bits < 60:
        return "Buena"
    if entropy_bits < 80:
        return "Fuerte"
    return "Muy fuerte"


def _validate_length(length: int, group_count: int) -> None:
    if not isinstance(length, int) or isinstance(length, bool) or not MIN_LENGTH <= length <= MAX_LENGTH:
        raise ValueError(f"La longitud debe estar entre {MIN_LENGTH} y {MAX_LENGTH} caracteres.")
    if length < group_count:
        raise ValueError(
            "La longitud debe permitir al menos un carácter de cada tipo seleccionado "
            f"(mínimo {group_count})."
        )


def _generate_from_groups(length: int, groups: tuple[str, ...]) -> str:
    pool = "".join(groups)
    characters = [secrets.choice(group) for group in groups]
    characters.extend(secrets.choice(pool) for _ in range(length - len(characters)))
    # SystemRandom también usa aleatoriedad del sistema operativo; no recurrimos
    # al generador pseudoaleatorio de ``random`` para ninguna parte de la clave.
    secrets.SystemRandom().shuffle(characters)
    return "".join(characters)


class ToggleOption(tk.Label):
    """A macOS-safe checkbox made with a label instead of a native button."""

    def __init__(
        self,
        parent: tk.Misc,
        *,
        text: str,
        variable: tk.BooleanVar,
        command: Callable[[], None] | None = None,
    ) -> None:
        super().__init__(
            parent,
            bg="#27384d",
            fg=TEXT,
            anchor="w",
            cursor="hand2",
            padx=9,
            pady=5,
            takefocus=True,
        )
        self._text = text
        self._variable = variable
        self._command = command
        self._enabled = True
        self._variable.trace_add("write", self._render)
        self.bind("<Button-1>", self._toggle)
        self.bind("<Return>", self._toggle)
        self.bind("<space>", self._toggle)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<FocusIn>", lambda _event: self.configure(highlightthickness=1, highlightbackground=ACCENT))
        self.bind("<FocusOut>", lambda _event: self.configure(highlightthickness=0))
        self._render()

    def _toggle(self, _event: tk.Event | None = None) -> str:
        if self._enabled:
            self._variable.set(not self._variable.get())
            if self._command is not None:
                self._command()
        return "break"

    def _render(self, *_args: object) -> None:
        selected = self._variable.get()
        marker = "✓" if selected else "□"
        self.configure(
            text=f"{marker}  {self._text}",
            bg="#164d45" if selected else "#27384d",
            fg=TEXT if self._enabled else "#7f8da0",
            cursor="hand2" if self._enabled else "arrow",
        )

    def _on_enter(self, _event: tk.Event) -> None:
        if self._enabled:
            self.configure(bg="#216459" if self._variable.get() else "#354c67")

    def _on_leave(self, _event: tk.Event) -> None:
        self._render()


class PasswordGeneratorApp:
    """Local graphical interface for creating and copying secure passwords."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Generar contraseñas seguras")
        self.root.geometry("860x650")
        self.root.minsize(690, 520)
        self.root.configure(bg=WINDOW_BG)
        self.root.grid_columnconfigure(0, weight=1)
        self.root.grid_rowconfigure(3, weight=1)
        self.root.protocol("WM_DELETE_WINDOW", self.close)

        self.length_var = tk.StringVar(value="20")
        self.quantity_var = tk.StringVar(value="1")
        self.lowercase_var = tk.BooleanVar(value=True)
        self.uppercase_var = tk.BooleanVar(value=True)
        self.digits_var = tk.BooleanVar(value=True)
        self.symbols_var = tk.BooleanVar(value=True)
        self.exclude_ambiguous_var = tk.BooleanVar(value=True)
        self.summary_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Las contraseñas se generan solo en este equipo y no se guardan.")
        self.passwords: list[str] = []

        self._build_ui()
        self.length_var.trace_add("write", lambda *_args: self._update_strength_estimate())
        self._update_strength_estimate()
        self.root.after(80, self._bring_to_front)

    def _build_ui(self) -> None:
        header = tk.Frame(self.root, bg=WINDOW_BG, padx=22, pady=16)
        header.grid(row=0, column=0, sticky="ew")
        tk.Label(
            header,
            text="Generar contraseñas seguras",
            bg=WINDOW_BG,
            fg=TEXT,
            font=("Arial", 20, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            header,
            text=(
                "Generación local con el origen criptográfico del sistema. "
                "No se guardan ni se envían contraseñas."
            ),
            bg=WINDOW_BG,
            fg=MUTED,
            anchor="w",
            justify=tk.LEFT,
            wraplength=800,
        ).pack(fill=tk.X, pady=(5, 0))

        settings = tk.Frame(self.root, bg=PANEL_BG, padx=14, pady=12)
        settings.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 8))
        settings.grid_columnconfigure(1, weight=1)
        settings.grid_columnconfigure(3, weight=1)

        tk.Label(settings, text="Longitud", bg=PANEL_BG, fg=TEXT).grid(row=0, column=0, sticky="w")
        tk.Entry(
            settings,
            textvariable=self.length_var,
            width=7,
            bg=INPUT_BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief=tk.FLAT,
        ).grid(row=0, column=1, sticky="w", padx=(8, 4))
        tk.Label(settings, text=f"({MIN_LENGTH}–{MAX_LENGTH})", bg=PANEL_BG, fg=MUTED).grid(
            row=0, column=1, sticky="w", padx=(68, 0)
        )
        tk.Label(settings, text="Cantidad", bg=PANEL_BG, fg=TEXT).grid(row=0, column=2, sticky="e", padx=(16, 0))
        tk.Entry(
            settings,
            textvariable=self.quantity_var,
            width=7,
            bg=INPUT_BG,
            fg=TEXT,
            insertbackground=TEXT,
            relief=tk.FLAT,
        ).grid(row=0, column=3, sticky="w", padx=(8, 4))
        tk.Label(settings, text=f"({MIN_QUANTITY}–{MAX_QUANTITY})", bg=PANEL_BG, fg=MUTED).grid(
            row=0, column=3, sticky="w", padx=(68, 0)
        )

        tk.Label(settings, text="Tipos de caracteres", bg=PANEL_BG, fg=TEXT).grid(
            row=1, column=0, columnspan=4, sticky="w", pady=(13, 5)
        )
        toggles = tk.Frame(settings, bg=PANEL_BG)
        toggles.grid(row=2, column=0, columnspan=4, sticky="ew")
        for column in range(4):
            toggles.grid_columnconfigure(column, weight=1)
        ToggleOption(
            toggles,
            text="Minúsculas",
            variable=self.lowercase_var,
            command=self._update_strength_estimate,
        ).grid(row=0, column=0, sticky="ew", padx=(0, 5))
        ToggleOption(
            toggles,
            text="Mayúsculas",
            variable=self.uppercase_var,
            command=self._update_strength_estimate,
        ).grid(row=0, column=1, sticky="ew", padx=5)
        ToggleOption(
            toggles,
            text="Números",
            variable=self.digits_var,
            command=self._update_strength_estimate,
        ).grid(row=0, column=2, sticky="ew", padx=5)
        ToggleOption(
            toggles,
            text="Símbolos",
            variable=self.symbols_var,
            command=self._update_strength_estimate,
        ).grid(row=0, column=3, sticky="ew", padx=(5, 0))
        ToggleOption(
            settings,
            text="Excluir caracteres ambiguos: 0, O, 1, I, l y |",
            variable=self.exclude_ambiguous_var,
            command=self._update_strength_estimate,
        ).grid(row=3, column=0, columnspan=4, sticky="w", pady=(10, 0))

        status = tk.Frame(self.root, bg=WINDOW_BG, padx=18)
        status.grid(row=2, column=0, sticky="ew", pady=(0, 6))
        tk.Label(status, textvariable=self.summary_var, bg=WINDOW_BG, fg=ACCENT, anchor="w").pack(
            side=tk.LEFT, fill=tk.X, expand=True
        )
        self.generate_button = FlatButton(
            status,
            text="Generar",
            command=self.generate,
            bg=ACCENT,
            fg=WINDOW_BG,
            hover_bg=ACCENT_HOVER,
            padx=18,
            pady=6,
        )
        self.generate_button.pack(side=tk.RIGHT)

        results_shell = tk.Frame(self.root, bg=PANEL_BG, padx=10, pady=10)
        results_shell.grid(row=3, column=0, sticky="nsew", padx=18, pady=(0, 8))
        results_shell.grid_columnconfigure(0, weight=1)
        results_shell.grid_rowconfigure(1, weight=1)
        tk.Label(
            results_shell,
            text="Contraseñas generadas",
            bg=PANEL_BG,
            fg=TEXT,
            font=("Arial", 12, "bold"),
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", pady=(0, 6))
        self.result_list = tk.Listbox(
            results_shell,
            bg=INPUT_BG,
            fg=TEXT,
            selectbackground="#2a5e6d",
            selectforeground=TEXT,
            activestyle="none",
            highlightthickness=1,
            highlightbackground=BORDER,
            highlightcolor=ACCENT,
            relief=tk.FLAT,
            exportselection=False,
            font=("Menlo", 13),
        )
        result_scrollbar = tk.Scrollbar(results_shell, orient=tk.VERTICAL, command=self.result_list.yview)
        self.result_list.configure(yscrollcommand=result_scrollbar.set)
        self.result_list.grid(row=1, column=0, sticky="nsew")
        result_scrollbar.grid(row=1, column=1, sticky="ns")
        self.result_list.bind("<<ListboxSelect>>", lambda _event: self._update_action_state())
        self.result_list.bind("<Double-1>", lambda _event: self.copy_selected())

        footer = tk.Frame(self.root, bg=WINDOW_BG, padx=18, pady=8)
        footer.grid(row=4, column=0, sticky="ew")
        self.copy_selected_button = FlatButton(
            footer,
            text="Copiar seleccionada",
            command=self.copy_selected,
            bg="#31445e",
            fg=TEXT,
            hover_bg="#45607f",
            disabled_bg="#202d3d",
            padx=10,
            pady=5,
        )
        self.copy_selected_button.pack(side=tk.LEFT)
        self.copy_all_button = FlatButton(
            footer,
            text="Copiar todas",
            command=self.copy_all,
            bg="#31445e",
            fg=TEXT,
            hover_bg="#45607f",
            disabled_bg="#202d3d",
            padx=10,
            pady=5,
        )
        self.copy_all_button.pack(side=tk.LEFT, padx=(8, 0))
        self.clear_button = FlatButton(
            footer,
            text="Borrar resultados",
            command=self.clear_results,
            bg="#3a4758",
            fg=TEXT,
            hover_bg="#526479",
            disabled_bg="#202d3d",
            padx=10,
            pady=5,
        )
        self.clear_button.pack(side=tk.LEFT, padx=(8, 0))
        FlatButton(
            footer,
            text="Cerrar",
            command=self.close,
            bg="#3a4758",
            fg=TEXT,
            hover_bg="#526479",
            padx=10,
            pady=5,
        ).pack(side=tk.RIGHT)
        tk.Label(
            footer,
            textvariable=self.status_var,
            bg=WINDOW_BG,
            fg=MUTED,
            anchor="w",
            justify=tk.LEFT,
            wraplength=380,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(16, 8))
        self._update_action_state()

    def _generation_options(self) -> dict[str, bool]:
        return {
            "include_lowercase": self.lowercase_var.get(),
            "include_uppercase": self.uppercase_var.get(),
            "include_digits": self.digits_var.get(),
            "include_symbols": self.symbols_var.get(),
            "exclude_ambiguous": self.exclude_ambiguous_var.get(),
        }

    def _update_strength_estimate(self) -> None:
        try:
            length = _parse_bounded_number(self.length_var.get(), "La longitud", MIN_LENGTH, MAX_LENGTH)
            groups = selected_character_groups(**self._generation_options())
        except ValueError as exc:
            self.summary_var.set(str(exc))
            return
        pool_size = sum(len(group) for group in groups)
        entropy = estimated_entropy_bits(length, groups)
        self.summary_var.set(
            f"Espacio de caracteres: {pool_size} · estimación: {entropy:.0f} bits · nivel: {strength_label(entropy)}"
        )

    def generate(self) -> None:
        try:
            length = _parse_bounded_number(self.length_var.get(), "La longitud", MIN_LENGTH, MAX_LENGTH)
            quantity = _parse_bounded_number(self.quantity_var.get(), "La cantidad", MIN_QUANTITY, MAX_QUANTITY)
            passwords = generate_passwords(quantity, length, **self._generation_options())
        except ValueError as exc:
            self.status_var.set(str(exc))
            messagebox.showerror("No se pudieron generar las contraseñas", str(exc), parent=self.root)
            return

        self.passwords = passwords
        self.result_list.delete(0, tk.END)
        for password in passwords:
            self.result_list.insert(tk.END, password)
        self.result_list.selection_set(0)
        self.result_list.activate(0)
        self.status_var.set(
            f"Se ha{'n' if quantity != 1 else ''} generado {quantity} contraseña{'s' if quantity != 1 else ''}. "
            "Cópiala solo cuando la necesites."
        )
        self._update_action_state()

    def copy_selected(self) -> None:
        selection = self.result_list.curselection()
        if not selection:
            self.status_var.set("Selecciona una contraseña para copiarla.")
            self._update_action_state()
            return
        self._copy_to_clipboard(self.result_list.get(selection[0]), "La contraseña seleccionada se ha copiado al portapapeles.")

    def copy_all(self) -> None:
        if not self.passwords:
            self.status_var.set("Aún no hay contraseñas para copiar.")
            self._update_action_state()
            return
        self._copy_to_clipboard("\n".join(self.passwords), "Todas las contraseñas se han copiado al portapapeles.")

    def _copy_to_clipboard(self, value: str, status: str) -> None:
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(value)
            self.root.update_idletasks()
        except tk.TclError as exc:
            self.status_var.set(f"No se pudo copiar al portapapeles: {exc}")
            return
        self.status_var.set(status)

    def clear_results(self) -> None:
        self.passwords.clear()
        self.result_list.delete(0, tk.END)
        self.status_var.set("Los resultados se han retirado de esta ventana.")
        self._update_action_state()

    def _update_action_state(self) -> None:
        has_results = bool(self.passwords)
        has_selection = bool(self.result_list.curselection())
        self.copy_selected_button.set_enabled(has_results and has_selection)
        self.copy_all_button.set_enabled(has_results)
        self.clear_button.set_enabled(has_results)

    def _bring_to_front(self) -> None:
        try:
            self.root.lift()
            self.root.focus_force()
        except tk.TclError:
            pass

    def close(self) -> None:
        try:
            self.root.destroy()
        except tk.TclError:
            pass


def _parse_bounded_number(value: str, label: str, minimum: int, maximum: int) -> int:
    try:
        number = int(value.strip())
    except ValueError as exc:
        raise ValueError(f"{label} debe ser un número entero.") from exc
    if not minimum <= number <= maximum:
        raise ValueError(f"{label} debe estar entre {minimum} y {maximum}.")
    return number


def main() -> None:
    root = tk.Tk()
    PasswordGeneratorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
