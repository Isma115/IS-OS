"""Shared Tk widgets for the Python scripts bundled with IS-OS."""

from __future__ import annotations

import tkinter as tk
from typing import Callable


class FlatButton(tk.Label):
    """Flat label-based button whose colors also work on macOS."""

    def __init__(
        self,
        parent: tk.Widget,
        *,
        text: str,
        command: Callable[[], None],
        bg: str,
        fg: str,
        hover_bg: str | None = None,
        disabled_bg: str | None = None,
        disabled_fg: str = "#7f8da0",
        **kwargs: object,
    ) -> None:
        super().__init__(parent, text=text, bg=bg, fg=fg, cursor="hand2", relief=tk.FLAT, **kwargs)
        self.command = command
        self.normal_bg = bg
        self.normal_fg = fg
        self.hover_bg = hover_bg or bg
        self.disabled_bg = disabled_bg or bg
        self.disabled_fg = disabled_fg
        self.enabled = True
        self.bind("<Button-1>", self._on_click)
        self.bind("<Return>", self._on_click)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)

    def set_enabled(self, enabled: bool) -> None:
        self.enabled = enabled
        if enabled:
            self.configure(bg=self.normal_bg, fg=self.normal_fg, cursor="hand2")
        else:
            self.configure(bg=self.disabled_bg, fg=self.disabled_fg, cursor="arrow")

    def _on_click(self, _event: tk.Event) -> str:
        if self.enabled:
            self.command()
        return "break"

    def _on_enter(self, _event: tk.Event) -> None:
        if self.enabled:
            self.configure(bg=self.hover_bg)

    def _on_leave(self, _event: tk.Event) -> None:
        if self.enabled:
            self.configure(bg=self.normal_bg)
