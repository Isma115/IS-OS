#!/usr/bin/env python3
"""Visor de parcelas con area de texto y tabla de datos."""

from __future__ import annotations

import tkinter as tk
from pathlib import Path
from tkinter import filedialog, ttk


class VisorParcelasView(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Visor de parcelas")
        self.configure(bg="#0b1626")

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)

        main = tk.Frame(self, bg="#0b1626")
        main.grid(row=0, column=0, sticky="nsew")
        main.grid_columnconfigure(0, weight=1)
        main.grid_rowconfigure(0, weight=1)
        main.grid_rowconfigure(1, weight=1)

        text_frame = tk.Frame(main, bg="#111e2f", padx=12, pady=12)
        text_frame.grid(row=0, column=0, sticky="nsew", pady=(0, 6))
        text_frame.grid_columnconfigure(1, weight=1)
        text_frame.grid_rowconfigure(1, weight=1)

        selector = tk.Frame(text_frame, bg="#111e2f")
        selector.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        selector.grid_columnconfigure(1, weight=1)

        tk.Label(
            selector,
            text="Fichero SHP",
            bg="#111e2f",
            fg="#a8b7ca",
            font=("Arial", 11, "bold"),
        ).grid(row=0, column=0, sticky="w", padx=(0, 8))

        self.shp_path_var = tk.StringVar()
        tk.Entry(
            selector,
            textvariable=self.shp_path_var,
            bg="#0b1626",
            fg="#f2f7ff",
            insertbackground="#f2f7ff",
            relief=tk.FLAT,
            font=("Arial", 11),
        ).grid(row=0, column=1, sticky="ew", padx=(0, 8))

        tk.Label(
            selector,
            text="Seleccionar",
            bg="#1f8f6a",
            fg="#ffffff",
            font=("Arial", 11, "bold"),
            cursor="hand2",
            padx=14,
            pady=4,
        ).grid(row=0, column=2, sticky="e")
        selector.bind("<Button-1>", lambda _e: self._select_shp(), add="+")

        self.text_area = tk.Text(
            text_frame,
            bg="#0b1626",
            fg="#f2f7ff",
            insertbackground="#f2f7ff",
            relief=tk.FLAT,
            font=("Menlo", 11),
            wrap="word",
        )
        self.text_area.grid(row=1, column=0, columnspan=2, sticky="nsew")

        # Tabla abajo (50% de la altura)
        table_frame = tk.Frame(main, bg="#111e2f", highlightthickness=1, highlightbackground="#263954")
        table_frame.grid(row=1, column=0, sticky="nsew", pady=(6, 0))
        table_frame.grid_columnconfigure(0, weight=1)
        table_frame.grid_rowconfigure(1, weight=1)

        tk.Label(
            table_frame,
            text="Tabla de datos",
            bg="#111e2f",
            fg="#a8b7ca",
            font=("Arial", 11, "bold"),
        ).grid(row=0, column=0, sticky="w", padx=12, pady=(10, 4))

        columns = ("col1", "col2", "col3")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=8)
        for col in columns:
            self.tree.heading(col, text=col.capitalize())
        self.tree.grid(row=1, column=0, sticky="nsew", padx=12, pady=(0, 12))

        scrollbar = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        scrollbar.grid(row=1, column=1, sticky="ns", pady=(0, 12))

        apply_dark_theme(self)

    def _select_shp(self) -> None:
        path = filedialog.askopenfilename(
            title="Seleccionar fichero SHP",
            filetypes=[("Shapefile", "*.shp"), ("Todos", "*.*")],
        )
        if path:
            self.shp_path_var.set(path)


def apply_dark_theme(widget: tk.Widget) -> None:
    style = ttk.Style(widget)
    style.theme_use("clam")
    style.configure(
        "Treeview",
        background="#0b1626",
        foreground="#f2f7ff",
        fieldbackground="#0b1626",
        borderwidth=0,
        font=("Arial", 11),
    )
    style.configure("Treeview.Heading", background="#142338", foreground="#f2f7ff", font=("Arial", 11, "bold"))
    style.map("Treeview", background=[("selected", "#12382f")], foreground=[("selected", "#e8fff5")])
    style.configure(
        "Vertical.TScrollbar",
        gripcount=0,
        background="#101d30",
        troughcolor="#091322",
        bordercolor="#091322",
        arrowcolor="#8fa2bb",
        darkcolor="#101d30",
        lightcolor="#101d30",
    )
    style.map(
        "Vertical.TScrollbar",
        background=[("active", "#17263b"), ("!active", "#101d30")],
        arrowcolor=[("active", "#31d08f"), ("!active", "#8fa2bb")],
    )


if __name__ == "__main__":
    app = VisorParcelasView()
    app.mainloop()