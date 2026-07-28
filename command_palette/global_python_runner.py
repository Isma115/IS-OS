from __future__ import annotations

import argparse
import ast
from dataclasses import dataclass
import os
from pathlib import Path
import queue
import re
import runpy
import shlex
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import traceback
from typing import Any


COLORS = {
    "bg": "#07111f",
    "panel": "#111e2f",
    "panel_alt": "#142338",
    "border": "#263954",
    "text": "#f2f7ff",
    "muted": "#a8b7ca",
    "accent": "#31d08f",
    "danger": "#9f2f19",
    "input": "#0b1626",
    "output": "#070d16",
}


@dataclass(frozen=True)
class ArgField:
    names: tuple[str, ...]
    dest: str
    label: str
    is_option: bool
    action: str
    required: bool
    default: str | bool
    help_text: str
    nargs: str


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Abre un script Python integrado en IS-OS")
    parser.add_argument("--app-root", required=True, help="Raiz de IS-OS")
    parser.add_argument("--scripts-root", required=True, help="Raiz del addon de scripts")
    parser.add_argument("--script", required=True, help="Script que se debe abrir")
    args = parser.parse_args(argv)

    try:
        app_root, _scripts_root, script = _validated_paths(
            Path(args.app_root),
            Path(args.scripts_root),
            Path(args.script),
        )
        resource_root = _scripts_root.resolve().parents[1]
        _prepare_script_import_paths(script, resource_root)
        os.chdir(app_root)
        if str(app_root) not in sys.path:
            sys.path.insert(0, str(app_root))

        if looks_like_window_script(script):
            _exec_window_script(script, app_root, resource_root)
            return 0

        root = tk.Tk()
        CommandScriptWindow(root, app_root, script, resource_root)
        root.mainloop()
    except Exception as exc:
        traceback.print_exc()
        _show_error(f"No se pudo abrir el script de IS-OS.\n\n{exc}")
        return 1
    return 0


def run_embedded_script(script: Path, arguments: list[str] | None = None) -> int:
    """Run a bundled Python tool inside the frozen application interpreter."""
    resolved_script = script.expanduser().resolve()
    if not resolved_script.is_file():
        raise FileNotFoundError(f"No existe el script Python integrado: {resolved_script}")

    configured_root = os.environ.get("IS_OS_RESOURCE_ROOT", "").strip()
    resource_root = Path(configured_root).expanduser().resolve() if configured_root else resolved_script.parents[3]
    _prepare_script_import_paths(resolved_script, resource_root)
    sys.argv = [str(resolved_script), *(arguments or [])]
    runpy.run_path(str(resolved_script), run_name="__main__")
    return 0


def _prepare_script_import_paths(script: Path, resource_root: Path) -> None:
    for path in (resource_root.resolve(), script.parent.resolve()):
        if str(path) not in sys.path:
            sys.path.insert(0, str(path))


def parse_argparse_fields(script_path: Path) -> list[ArgField]:
    try:
        tree = ast.parse(script_path.read_text(encoding="utf-8"))
    except (OSError, SyntaxError, UnicodeError):
        return []

    fields: list[ArgField] = []
    for node in ast.walk(tree):
        if not isinstance(node, ast.Call) or not isinstance(node.func, ast.Attribute):
            continue
        if node.func.attr != "add_argument":
            continue

        names = tuple(
            value
            for arg in node.args
            if isinstance((value := _literal(arg, None)), str) and value
        )
        if not names:
            continue
        action = str(_literal(_keyword(node, "action"), "store"))
        is_option = any(name.startswith("-") for name in names)
        nargs = str(_literal(_keyword(node, "nargs"), ""))
        required = bool(_literal(_keyword(node, "required"), False))
        if not is_option and nargs not in {"?", "*"}:
            required = True

        dest = str(_literal(_keyword(node, "dest"), ""))
        preferred_name = next((name for name in names if name.startswith("--")), names[0])
        if not dest:
            dest = preferred_name.lstrip("-").replace("-", "_")
        label = preferred_name.lstrip("-").replace("-", " ") or dest.replace("_", " ")
        default_node = _keyword(node, "default")
        if action == "store_true" and default_node is None:
            default: str | bool = False
        elif action == "store_false" and default_node is None:
            default = True
        else:
            default_value = _literal(default_node, "")
            default = default_value if isinstance(default_value, bool) else str(default_value or "")

        fields.append(
            ArgField(
                names=names,
                dest=dest,
                label=label,
                is_option=is_option,
                action=action,
                required=required,
                default=default,
                help_text=str(_literal(_keyword(node, "help"), "")),
                nargs=nargs,
            )
        )
    return fields


def looks_like_window_script(script_path: Path) -> bool:
    try:
        source = script_path.read_text(encoding="utf-8", errors="ignore")
    except OSError:
        return False
    markers = (
        "tk.Tk(",
        "tkinter.Tk(",
        ".mainloop(",
        "QApplication(",
        "ctk.CTk(",
        "customtkinter.CTk(",
    )
    return any(marker in source for marker in markers)


def build_script_command(
    script: Path,
    fields: list[ArgField],
    values: dict[str, str | bool],
    extra_args: str = "",
) -> list[str]:
    if getattr(sys, "frozen", False):
        command = [str(Path(sys.executable).absolute()), "--is-os-embedded-script", str(script.resolve())]
    else:
        command = [str(Path(sys.executable).absolute()), str(script.resolve())]
    missing: list[str] = []
    for field in fields:
        raw_value = values.get(field.dest, field.default)
        if field.action in {"store_true", "store_false"}:
            enabled = bool(raw_value)
            if (field.action == "store_true" and enabled) or (field.action == "store_false" and not enabled):
                command.append(field.names[-1])
            continue

        value = str(raw_value or "").strip()
        if field.required and not value:
            missing.append(field.label)
            continue
        if not value:
            continue

        if field.action == "append":
            entries = shlex.split(value)
            for entry in entries:
                if field.is_option:
                    command.append(field.names[-1])
                command.append(entry)
            continue

        entries = shlex.split(value) if field.nargs in {"*", "+", "..."} else [value]
        if field.is_option:
            command.append(field.names[-1])
        command.extend(entries)

    if missing:
        raise ValueError("Faltan parametros obligatorios: " + ", ".join(missing))
    if extra_args.strip():
        command.extend(shlex.split(extra_args))
    return command


class CommandScriptWindow:
    def __init__(self, root: tk.Tk, app_root: Path, script: Path, resource_root: Path | None = None) -> None:
        self.root = root
        self.app_root = app_root
        self.script = script
        self.resource_root = resource_root or app_root
        self.fields = parse_argparse_fields(script)
        self.vars: dict[str, tk.Variable] = {}
        self.messages: queue.Queue[tuple[str, str]] = queue.Queue()
        self.process: subprocess.Popen[str] | None = None

        title = _display_title(script.stem)
        root.title(f"Python {title}")
        root.geometry("1000x760")
        root.minsize(760, 540)
        root.configure(bg=COLORS["bg"])
        root.grid_columnconfigure(0, weight=1)
        root.grid_rowconfigure(3, weight=1)
        root.protocol("WM_DELETE_WINDOW", self._close)

        self._build_header(title)
        self._build_form()
        self._build_controls()
        self._build_output()
        self._refresh_command_preview()
        self.root.after(100, self._poll_messages)
        self.root.after(80, self._bring_to_front)

    def _build_header(self, title: str) -> None:
        header = tk.Frame(self.root, bg=COLORS["bg"], padx=22, pady=16)
        header.grid(row=0, column=0, sticky="ew")
        tk.Label(
            header,
            text=f"Python {title}",
            bg=COLORS["bg"],
            fg=COLORS["text"],
            font=("Arial", 20, "bold"),
            anchor="w",
        ).pack(fill=tk.X)
        tk.Label(
            header,
            text=_script_label(self.script, self.app_root),
            bg=COLORS["bg"],
            fg=COLORS["muted"],
            font=("Menlo", 10),
            anchor="w",
        ).pack(fill=tk.X, pady=(5, 0))

    def _build_form(self) -> None:
        shell = tk.Frame(self.root, bg=COLORS["panel"], padx=10, pady=10)
        shell.grid(row=1, column=0, sticky="nsew", padx=20, pady=(0, 10))
        shell.grid_columnconfigure(0, weight=1)
        shell.grid_rowconfigure(0, weight=1)

        canvas = tk.Canvas(
            shell,
            bg=COLORS["panel"],
            highlightthickness=0,
            height=min(320, max(110, 42 * max(1, len(self.fields)))),
        )
        scrollbar = ttk.Scrollbar(shell, orient=tk.VERTICAL, command=canvas.yview)
        form = tk.Frame(canvas, bg=COLORS["panel"])
        form.grid_columnconfigure(1, weight=1)
        form.grid_columnconfigure(3, weight=1)
        window_id = canvas.create_window((0, 0), window=form, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        form.bind("<Configure>", lambda _event: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda event: canvas.itemconfigure(window_id, width=event.width))
        canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        if not self.fields:
            tk.Label(
                form,
                text="Este script no declara parametros argparse. Puedes usar Argumentos extra.",
                bg=COLORS["panel"],
                fg=COLORS["muted"],
                anchor="w",
            ).grid(row=0, column=0, columnspan=4, sticky="ew", padx=8, pady=12)

        for row, field in enumerate(self.fields):
            self._field_row(form, row, field)

    def _field_row(self, parent: tk.Frame, row: int, field: ArgField) -> None:
        label = field.label + (" *" if field.required else "")
        tk.Label(
            parent,
            text=label,
            bg=COLORS["panel"],
            fg=COLORS["text"],
            anchor="w",
        ).grid(row=row, column=0, sticky="w", padx=(8, 10), pady=5)

        if field.action in {"store_true", "store_false"}:
            variable = tk.BooleanVar(value=bool(field.default))
            tk.Checkbutton(
                parent,
                variable=variable,
                bg=COLORS["panel"],
                activebackground=COLORS["panel"],
                selectcolor=COLORS["input"],
            ).grid(row=row, column=1, sticky="w", pady=5)
        else:
            default_value = str(field.default or "")
            if _is_environment_field(field) and not default_value:
                default_value = _default_env_path(self.app_root)
            variable = tk.StringVar(value=default_value)
            tk.Entry(
                parent,
                textvariable=variable,
                bg=COLORS["input"],
                fg=COLORS["text"],
                insertbackground=COLORS["text"],
                relief=tk.FLAT,
            ).grid(row=row, column=1, sticky="ew", pady=5)
            if _looks_like_path_field(field):
                tk.Button(
                    parent,
                    text="...",
                    command=lambda current=field: self._browse(current),
                    bg=COLORS["panel_alt"],
                    fg=COLORS["text"],
                    relief=tk.FLAT,
                    width=3,
                ).grid(row=row, column=2, padx=6, pady=5)

        self.vars[field.dest] = variable
        variable.trace_add("write", self._refresh_command_preview)
        if field.help_text:
            tk.Label(
                parent,
                text=field.help_text,
                bg=COLORS["panel"],
                fg=COLORS["muted"],
                justify=tk.LEFT,
                anchor="w",
                wraplength=330,
            ).grid(row=row, column=3, sticky="ew", padx=(6, 8), pady=5)

    def _build_controls(self) -> None:
        controls = tk.Frame(self.root, bg=COLORS["bg"], padx=20)
        controls.grid(row=2, column=0, sticky="ew", pady=(0, 10))
        controls.grid_columnconfigure(1, weight=1)

        tk.Label(
            controls,
            text="Argumentos extra",
            bg=COLORS["bg"],
            fg=COLORS["muted"],
        ).grid(row=0, column=0, sticky="w", padx=(0, 10))
        self.extra_args_var = tk.StringVar()
        self.extra_args_var.trace_add("write", self._refresh_command_preview)
        tk.Entry(
            controls,
            textvariable=self.extra_args_var,
            bg=COLORS["input"],
            fg=COLORS["text"],
            insertbackground=COLORS["text"],
            relief=tk.FLAT,
        ).grid(row=0, column=1, sticky="ew")

        self.run_button = tk.Button(
            controls,
            text="Ejecutar",
            command=self.run_script,
            bg=COLORS["accent"],
            fg="#062014",
            relief=tk.FLAT,
            padx=18,
        )
        self.run_button.grid(row=0, column=2, padx=(10, 0))
        self.stop_button = tk.Button(
            controls,
            text="Detener",
            command=self.stop_script,
            bg=COLORS["danger"],
            fg="#ffffff",
            relief=tk.FLAT,
            padx=18,
            state=tk.DISABLED,
        )
        self.stop_button.grid(row=0, column=3, padx=(8, 0))

        self.command_var = tk.StringVar()
        tk.Label(
            controls,
            textvariable=self.command_var,
            bg=COLORS["panel_alt"],
            fg=COLORS["muted"],
            font=("Menlo", 9),
            anchor="w",
            justify=tk.LEFT,
            wraplength=900,
            padx=8,
            pady=6,
        ).grid(row=1, column=0, columnspan=4, sticky="ew", pady=(8, 0))

    def _build_output(self) -> None:
        output_frame = tk.Frame(self.root, bg=COLORS["bg"], padx=20, pady=(0, 18))
        output_frame.grid(row=3, column=0, sticky="nsew")
        output_frame.grid_columnconfigure(0, weight=1)
        output_frame.grid_rowconfigure(1, weight=1)
        self.status_var = tk.StringVar(value="Preparado.")
        tk.Label(
            output_frame,
            textvariable=self.status_var,
            bg=COLORS["bg"],
            fg=COLORS["muted"],
            anchor="w",
        ).grid(row=0, column=0, sticky="ew", pady=(0, 5))
        self.output = tk.Text(
            output_frame,
            bg=COLORS["output"],
            fg=COLORS["text"],
            insertbackground=COLORS["text"],
            font=("Menlo", 10),
            relief=tk.FLAT,
            wrap=tk.WORD,
        )
        scrollbar = ttk.Scrollbar(output_frame, orient=tk.VERTICAL, command=self.output.yview)
        self.output.configure(yscrollcommand=scrollbar.set)
        self.output.grid(row=1, column=0, sticky="nsew")
        scrollbar.grid(row=1, column=1, sticky="ns")

    def _browse(self, field: ArgField) -> None:
        text = " ".join((field.dest, *field.names, field.help_text)).casefold()
        if any(token in text for token in ("directorio", "carpeta", "directory", "folder", "_dir")):
            selected = filedialog.askdirectory(parent=self.root)
        elif any(token in text for token in ("output", "salida", "destino")):
            selected = filedialog.asksaveasfilename(parent=self.root)
        else:
            selected = filedialog.askopenfilename(parent=self.root)
        if selected:
            self.vars[field.dest].set(selected)

    def _values(self) -> dict[str, str | bool]:
        return {name: variable.get() for name, variable in self.vars.items()}

    def _command(self) -> list[str]:
        return build_script_command(self.script, self.fields, self._values(), self.extra_args_var.get())

    def _refresh_command_preview(self, *_args: object) -> None:
        if not hasattr(self, "command_var"):
            return
        try:
            command = self._command()
            preview = " ".join(shlex.quote(part) for part in command)
        except (ValueError, tk.TclError):
            preview = f"{Path(sys.executable).name} {self.script.name}"
        self.command_var.set(preview)

    def run_script(self) -> None:
        if self.process is not None:
            return
        try:
            command = self._command()
        except ValueError as exc:
            messagebox.showwarning("Parametros", str(exc), parent=self.root)
            return

        self.output.delete("1.0", tk.END)
        self.output.insert(tk.END, "$ " + " ".join(shlex.quote(part) for part in command) + "\n\n")
        self.status_var.set("Ejecutando...")
        self.run_button.configure(state=tk.DISABLED)
        self.stop_button.configure(state=tk.NORMAL)
        threading.Thread(target=self._worker, args=(command,), daemon=True).start()

    def _worker(self, command: list[str]) -> None:
        try:
            self.process = subprocess.Popen(
                command,
                cwd=str(self.app_root),
                env=_script_environment(self.app_root, self.resource_root),
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                bufsize=1,
            )
            assert self.process.stdout is not None
            for line in self.process.stdout:
                self.messages.put(("line", line))
            return_code = self.process.wait()
            self.messages.put(("done", f"\nProceso finalizado con codigo {return_code}.\n"))
        except Exception as exc:
            self.messages.put(("done", f"\nError ejecutando el script: {exc}\n"))

    def stop_script(self) -> None:
        if self.process is not None and self.process.poll() is None:
            self.process.terminate()
            self.status_var.set("Deteniendo proceso...")

    def _poll_messages(self) -> None:
        try:
            while True:
                kind, text = self.messages.get_nowait()
                self.output.insert(tk.END, text)
                self.output.see(tk.END)
                if kind == "done":
                    self.process = None
                    self.status_var.set("Proceso finalizado.")
                    self.run_button.configure(state=tk.NORMAL)
                    self.stop_button.configure(state=tk.DISABLED)
        except queue.Empty:
            pass
        try:
            self.root.after(100, self._poll_messages)
        except tk.TclError:
            return

    def _bring_to_front(self) -> None:
        try:
            self.root.lift()
            self.root.focus_force()
        except tk.TclError:
            return

    def _close(self) -> None:
        if self.process is not None and self.process.poll() is None:
            self.process.terminate()
        self.root.destroy()


def _validated_paths(app_root: Path, scripts_root: Path, script: Path) -> tuple[Path, Path, Path]:
    resolved_app = app_root.expanduser().resolve()
    resolved_scripts = scripts_root.expanduser().resolve()
    resolved_script = script.expanduser().resolve()
    if not resolved_app.is_dir():
        raise FileNotFoundError(f"No existe la raiz de IS-OS: {resolved_app}")
    if not (resolved_scripts / "manifest.json").is_file():
        raise FileNotFoundError(f"No existe el addon de scripts de IS-OS: {resolved_scripts}")
    if not resolved_script.is_file() or resolved_script.suffix.lower() != ".py":
        raise FileNotFoundError(f"No existe el script Python: {resolved_script}")
    try:
        relative_path = resolved_script.relative_to(resolved_scripts)
    except ValueError as exc:
        raise ValueError(f"El script no esta dentro del addon {resolved_scripts}") from exc
    if len(relative_path.parts) < 2:
        raise ValueError(f"El archivo no es una herramienta ejecutable: {resolved_script}")
    return resolved_app, resolved_scripts, resolved_script


def _exec_window_script(script: Path, app_root: Path, resource_root: Path | None = None) -> None:
    if getattr(sys, "frozen", False):
        _prepare_script_import_paths(script, resource_root or app_root)
        sys.argv = [str(script)]
        runpy.run_path(str(script), run_name="__main__")
        return

    executable = Path(sys.executable).absolute()
    os.execve(str(executable), [str(executable), str(script)], _script_environment(app_root, resource_root))


def _script_environment(app_root: Path, resource_root: Path | None = None) -> dict[str, str]:
    environment = os.environ.copy()
    existing_python_path = environment.get("PYTHONPATH", "").strip()
    # Keep the caller's path spelling.  On macOS /var and /private/var can
    # refer to the same location, but child processes and tests may rely on
    # the path supplied by the application.
    roots = [Path(app_root).absolute()]
    if resource_root is not None:
        roots.append(Path(resource_root).absolute())
    python_paths = [item for item in existing_python_path.split(os.pathsep) if item]
    for root in reversed(roots):
        root_text = str(root)
        if root_text not in python_paths:
            python_paths.insert(0, root_text)
    environment["PYTHONPATH"] = os.pathsep.join(python_paths)
    environment["IS_OS_DATA_ROOT"] = str(Path(app_root).absolute())
    if resource_root is not None:
        environment["IS_OS_RESOURCE_ROOT"] = str(Path(resource_root).absolute())

    env_path = app_root / ".env"
    if env_path.is_file():
        environment.setdefault("HIDRASMART_ENV_PATH", str(env_path))
        environment.setdefault("HIDRASMART_GLOBAL_ENV", str(env_path))
    return environment


def _script_label(script: Path, app_root: Path) -> str:
    try:
        return str(script.relative_to(app_root))
    except ValueError:
        return str(script)


def _literal(node: ast.AST | None, default: Any = "") -> Any:
    if node is None:
        return default
    try:
        return ast.literal_eval(node)
    except Exception:
        return default


def _keyword(call: ast.Call, name: str) -> ast.AST | None:
    return next((keyword.value for keyword in call.keywords if keyword.arg == name), None)


def _is_environment_field(field: ArgField) -> bool:
    normalized = field.dest.casefold().replace("-", "_")
    return normalized in {"env", "env_file", "env_path", "dotenv", "dotenv_file", "dotenv_path"}


def _default_env_path(app_root: Path) -> str:
    configured = os.environ.get("HIDRASMART_ENV_PATH") or os.environ.get("HIDRASMART_GLOBAL_ENV")
    if configured:
        return configured
    candidate = app_root / ".env"
    return str(candidate) if candidate.is_file() else ""


def _looks_like_path_field(field: ArgField) -> bool:
    text = " ".join((field.dest, *field.names, field.help_text)).casefold()
    return any(
        token in text
        for token in (
            "path",
            "ruta",
            "file",
            "archivo",
            "excel",
            "csv",
            "json",
            "shp",
            "env",
            "output",
            "salida",
            "directorio",
            "carpeta",
        )
    )


def _humanize(value: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"[_-]+", " ", value)).strip()


def _display_title(value: str) -> str:
    text = _humanize(value)
    return text[:1].upper() + text[1:]


def _show_error(message: str) -> None:
    try:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("Scripts Python de IS-OS", message, parent=root)
        root.destroy()
    except Exception:
        return


if __name__ == "__main__":
    raise SystemExit(main())
