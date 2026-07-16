from __future__ import annotations

from dataclasses import dataclass
import platform
import queue
import re
import shutil
import subprocess
import threading
import time
import tkinter as tk
from tkinter import ttk

import psutil


REFRESH_SECONDS = 2.0


@dataclass(frozen=True)
class ProcessUsage:
    name: str
    pid: int
    cpu_percent: float
    ram_mb: float
    ram_percent: float
    gpu_mb: float | None
    threads: int


@dataclass(frozen=True)
class ProcessTotals:
    cpu_percent: float
    ram_mb: float
    ram_percent: float
    gpu_mb: float | None
    threads: int


def _calculate_process_totals(rows) -> ProcessTotals:
    gpu_values = [row.gpu_mb for row in rows if row.gpu_mb is not None]
    return ProcessTotals(
        cpu_percent=sum(row.cpu_percent for row in rows),
        ram_mb=sum(row.ram_mb for row in rows),
        ram_percent=sum(row.ram_percent for row in rows),
        gpu_mb=sum(gpu_values) if gpu_values else None,
        threads=sum(row.threads for row in rows),
    )


@dataclass(frozen=True)
class SystemSnapshot:
    timestamp: float
    cpu_percent: float
    ram_used_gb: float
    ram_total_gb: float
    ram_percent: float
    gpu_memory_mb: float | None
    process_count: int
    processes: tuple[ProcessUsage, ...]
    system_cpu_percent: float
    system_ram_percent: float
    system_gpu_percent: float | None
    process_access_limited: bool = False


USAGE_COLORS = {
    "normal": (None, "#e7eaf0"),
    "yellow": ("#d6a514", "#17191d"),
    "red": ("#c83b3b", "#ffffff"),
    "maroon": ("#681426", "#ffffff"),
}


def _percentage_level(value: float) -> str:
    if value >= 80.0:
        return "maroon"
    if value >= 50.0:
        return "red"
    if value >= 25.0:
        return "yellow"
    return "normal"


def _gpu_memory_level(value_mb: float | None) -> str:
    if value_mb is None or value_mb < 256.0:
        return "normal"
    if value_mb >= 4096.0:
        return "maroon"
    if value_mb >= 1024.0:
        return "red"
    return "yellow"


def _format_gpu_memory(value_mb: float) -> str:
    return f"{value_mb:.1f} MB"


class ProcessUsageTable(tk.Frame):
    COLUMNS = (
        ("name", "Aplicacion / proceso", 280, tk.W),
        ("pid", "PID", 70, tk.E),
        ("cpu", "CPU %", 85, tk.E),
        ("ram", "RAM MB", 100, tk.E),
        ("ram_percent", "RAM %", 85, tk.E),
        ("gpu", "GPU MB", 95, tk.E),
        ("threads", "Hilos", 70, tk.E),
    )
    ROW_HEIGHT = 38

    def __init__(self, parent: tk.Widget, on_sort) -> None:
        super().__init__(parent, bg="#22252a")
        self._on_sort = on_sort
        self._rows: list[ProcessUsage] = []
        self._all_rows: tuple[ProcessUsage, ...] = ()
        self._widths: list[int] = [column[2] for column in self.COLUMNS]

        self.header = tk.Frame(self, bg="#292d33", height=46)
        self.header.pack(fill=tk.X)
        self.header.pack_propagate(False)
        self._header_labels: list[tk.Label] = []
        for key, title, _width, anchor in self.COLUMNS:
            label = tk.Label(
                self.header,
                text=title,
                bg="#292d33",
                fg="#aeb5c0",
                anchor=anchor,
                padx=12,
                font=("Arial", 12, "bold"),
                cursor="hand2",
            )
            label.bind("<Button-1>", lambda _event, column=key: self._on_sort(column))
            self._header_labels.append(label)

        body = tk.Frame(self, bg="#1c1f23")
        body.pack(fill=tk.BOTH, expand=True)
        self.canvas = tk.Canvas(
            body,
            bg="#1c1f23",
            highlightthickness=0,
            borderwidth=0,
            yscrollincrement=self.ROW_HEIGHT,
        )
        self.scrollbar = ttk.Scrollbar(body, orient=tk.VERTICAL, command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.canvas.bind("<Configure>", self._on_resize)
        self.canvas.bind("<MouseWheel>", self._on_mousewheel)
        self.canvas.bind("<Enter>", lambda _event: self.canvas.focus_set())

    def set_rows(self, rows: list[ProcessUsage], all_rows: tuple[ProcessUsage, ...]) -> None:
        self._rows = rows
        self._all_rows = all_rows
        self._draw()

    def _on_resize(self, _event=None) -> None:
        available = max(1, self.canvas.winfo_width())
        fixed = sum(column[2] for column in self.COLUMNS[1:])
        self._widths = [max(190, available - fixed)] + [column[2] for column in self.COLUMNS[1:]]
        self._layout_headers()
        self._draw()

    def _layout_headers(self) -> None:
        for index, label in enumerate(self._header_labels):
            label.place(x=sum(self._widths[:index]), y=0, width=self._widths[index], height=46)

    def _draw(self) -> None:
        self.canvas.delete("all")
        total_width = sum(self._widths)
        totals = _calculate_process_totals(self._all_rows)
        total_values = (
            "TOTAL · TODOS LOS PROCESOS",
            "—",
            f"{totals.cpu_percent:.1f}",
            f"{totals.ram_mb:.1f}",
            f"{totals.ram_percent:.1f}",
            "N/D" if totals.gpu_mb is None else f"{totals.gpu_mb:.1f}",
            str(totals.threads),
        )
        total_levels = (
            "normal",
            "normal",
            _percentage_level(totals.cpu_percent),
            _percentage_level(totals.ram_percent),
            _percentage_level(totals.ram_percent),
            _gpu_memory_level(totals.gpu_mb),
            "normal",
        )
        display_rows = [(total_values, total_levels, True)]
        for row in self._rows:
            values = (
                row.name,
                str(row.pid),
                f"{row.cpu_percent:.1f}",
                f"{row.ram_mb:.1f}",
                f"{row.ram_percent:.1f}",
                "N/D" if row.gpu_mb is None else f"{row.gpu_mb:.1f}",
                str(row.threads),
            )
            levels = (
                "normal",
                "normal",
                _percentage_level(row.cpu_percent),
                _percentage_level(row.ram_percent),
                _percentage_level(row.ram_percent),
                _gpu_memory_level(row.gpu_mb),
                "normal",
            )
            display_rows.append((values, levels, False))

        for row_index, (values, levels, is_total) in enumerate(display_rows):
            y1 = row_index * self.ROW_HEIGHT
            y2 = y1 + self.ROW_HEIGHT
            base = "#26303b" if is_total else ("#1c1f23" if row_index % 2 == 0 else "#202328")
            x = 0
            for column_index, ((_, _, width, anchor), value, level) in enumerate(zip(self.COLUMNS, values, levels)):
                width = self._widths[column_index]
                cell_bg, text_color = USAGE_COLORS[level]
                self.canvas.create_rectangle(x, y1, x + width, y2, fill=cell_bg or base, outline="#292d33", width=1)
                if anchor == tk.W:
                    text_x, canvas_anchor = x + 13, "w"
                else:
                    text_x, canvas_anchor = x + width - 13, "e"
                self.canvas.create_text(
                    text_x,
                    y1 + self.ROW_HEIGHT / 2,
                    text=value,
                    fill=text_color,
                    anchor=canvas_anchor,
                    font=("Arial", 12, "bold" if is_total or level != "normal" else "normal"),
                )
                x += width
        total_height = max(self.canvas.winfo_height(), len(display_rows) * self.ROW_HEIGHT)
        self.canvas.configure(scrollregion=(0, 0, total_width, total_height))

    def _on_mousewheel(self, event) -> str:
        self.canvas.yview_scroll(-1 if event.delta > 0 else 1, "units")
        return "break"


class SystemUsageCollector:
    """Collects system metrics without touching Tk from the worker thread."""

    def __init__(self) -> None:
        self._known_processes: dict[int, psutil.Process] = {}
        psutil.cpu_percent(interval=None)

    def collect(self) -> SystemSnapshot:
        system_gpu_percent, gpu_memory = _read_gpu_usage()
        rows: list[ProcessUsage] = []
        current_pids: set[int] = set()
        process_access_limited = False
        cpu_count = max(1, psutil.cpu_count(logical=True) or 1)

        try:
            processes = psutil.process_iter(["pid", "name", "memory_info", "memory_percent", "num_threads"])
            for process in processes:
                try:
                    pid = process.pid
                    current_pids.add(pid)
                    tracked = self._known_processes.get(pid)
                    if tracked is None:
                        tracked = process
                        tracked.cpu_percent(interval=None)
                        self._known_processes[pid] = tracked
                        cpu_percent = 0.0
                    else:
                        cpu_percent = tracked.cpu_percent(interval=None)

                    info = process.info
                    memory_info = info.get("memory_info")
                    rows.append(
                        ProcessUsage(
                            name=info.get("name") or f"Proceso {pid}",
                            pid=pid,
                            # psutil reports 100% per fully occupied core. Divide
                            # by the logical CPU count so rows and the global
                            # process total share the same 0–100% scale.
                            cpu_percent=max(0.0, float(cpu_percent)) / cpu_count,
                            ram_mb=(memory_info.rss / (1024**2)) if memory_info else 0.0,
                            ram_percent=max(0.0, float(info.get("memory_percent") or 0.0)),
                            gpu_mb=gpu_memory.get(pid),
                            threads=max(0, int(info.get("num_threads") or 0)),
                        )
                    )
                except (psutil.AccessDenied, psutil.NoSuchProcess, psutil.ZombieProcess, OSError):
                    continue
        except (PermissionError, psutil.AccessDenied, OSError):
            # Sandboxed macOS processes may expose global metrics but deny KERN_PROC_ALL.
            process_access_limited = True

        if not process_access_limited:
            for stale_pid in self._known_processes.keys() - current_pids:
                self._known_processes.pop(stale_pid, None)

        memory = psutil.virtual_memory()
        rows.sort(key=lambda item: (item.cpu_percent, item.ram_mb), reverse=True)
        totals = _calculate_process_totals(rows)
        return SystemSnapshot(
            timestamp=time.time(),
            cpu_percent=totals.cpu_percent,
            ram_used_gb=totals.ram_mb / 1024,
            ram_total_gb=memory.total / (1024**3),
            ram_percent=totals.ram_percent,
            gpu_memory_mb=totals.gpu_mb,
            process_count=len(rows),
            processes=tuple(rows),
            system_cpu_percent=float(psutil.cpu_percent(interval=None)),
            system_ram_percent=float(memory.percent),
            system_gpu_percent=system_gpu_percent,
            process_access_limited=process_access_limited,
        )


class SystemMonitorWindow:
    def __init__(self, parent: tk.Misc) -> None:
        self.parent = parent
        self.window = tk.Toplevel(parent)
        self.window.title("Diagnostico de ejecucion")
        self.window.geometry("1080x650")
        self.window.minsize(820, 500)
        self.window.configure(bg="#17191d")
        self.window.protocol("WM_DELETE_WINDOW", self.close)

        self._results: queue.Queue[SystemSnapshot | Exception] = queue.Queue(maxsize=1)
        self._stop_event = threading.Event()
        self._refresh_event = threading.Event()
        self._paused = False
        self._sort_column = "cpu"
        self._sort_reverse = True
        self._last_snapshot: SystemSnapshot | None = None
        self._after_id: str | None = None

        self._build_ui()
        self._start_worker()
        self._poll_results()

    def show(self) -> None:
        self.window.deiconify()
        self.window.lift()
        self.window.focus_force()

    def close(self) -> None:
        self._stop_event.set()
        self._refresh_event.set()
        if self._after_id is not None:
            try:
                self.window.after_cancel(self._after_id)
            except tk.TclError:
                pass
        global _active_monitor
        _active_monitor = None
        self.window.destroy()

    def _build_ui(self) -> None:
        self._configure_styles()

        header = tk.Frame(self.window, bg="#17191d")
        header.pack(fill=tk.X, padx=22, pady=(18, 14))
        tk.Label(
            header,
            text="Diagnostico de ejecucion",
            bg="#17191d",
            fg="#f4f6f8",
            font=("Arial", 23, "bold"),
        ).pack(side=tk.LEFT)

        self.pause_button = self._make_action_button(header, "Pausar", self._toggle_pause)
        self.pause_button.pack(side=tk.RIGHT, padx=(8, 0))
        self._make_action_button(header, "Actualizar ahora", self._request_refresh).pack(side=tk.RIGHT)

        cards = tk.Frame(self.window, bg="#17191d")
        cards.pack(fill=tk.X, padx=22)
        for column in range(4):
            cards.grid_columnconfigure(column, weight=1, uniform="metric")
        self.cpu_value = self._make_card(cards, 0, "CPU · SUMA PROCESOS", "Analizando...", "#65a9ff")
        self.ram_value = self._make_card(cards, 1, "RAM · SUMA RSS", "Analizando...", "#9d8cff")
        self.gpu_value = self._make_card(cards, 2, "GPU · SUMA PROCESOS", "Analizando...", "#54d6a0")
        self.process_value = self._make_card(cards, 3, "PROCESOS", "Analizando...", "#ffb45e")

        content = tk.Frame(self.window, bg="#22252a", highlightthickness=1, highlightbackground="#30343b")
        content.pack(fill=tk.BOTH, expand=True, padx=22, pady=(18, 14))

        filter_row = tk.Frame(content, bg="#22252a")
        filter_row.pack(fill=tk.X, padx=14, pady=12)
        tk.Label(
            filter_row,
            text="Procesos en ejecucion",
            bg="#22252a",
            fg="#f4f6f8",
            font=("Arial", 15, "bold"),
        ).pack(side=tk.LEFT)
        self.filter_var = tk.StringVar()
        self.filter_var.trace_add("write", lambda *_args: self._render_processes())
        ttk.Entry(filter_row, textvariable=self.filter_var, style="Monitor.TEntry", width=28).pack(side=tk.RIGHT)
        tk.Label(
            filter_row,
            text="Buscar por nombre o PID",
            bg="#22252a",
            fg="#8f96a3",
            font=("Arial", 12),
        ).pack(side=tk.RIGHT, padx=(0, 10))

        table_frame = tk.Frame(content, bg="#22252a")
        table_frame.pack(fill=tk.BOTH, expand=True, padx=1)
        self.process_table = ProcessUsageTable(table_frame, self._change_sort)
        self.process_table.pack(fill=tk.BOTH, expand=True)

        self.status_var = tk.StringVar(value="Iniciando analisis automatico...")
        status_bar = tk.Frame(self.window, bg="#17191d")
        status_bar.pack(fill=tk.X, padx=22, pady=(0, 14))
        self.activity_dot = tk.Label(status_bar, text="●", bg="#17191d", fg="#54d6a0", font=("Arial", 13))
        self.activity_dot.pack(side=tk.LEFT)
        tk.Label(
            status_bar,
            textvariable=self.status_var,
            anchor="w",
            bg="#17191d",
            fg="#9ca3af",
            font=("Arial", 11),
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(7, 0))
        tk.Label(
            status_bar,
            text="Ordena pulsando una columna",
            bg="#17191d",
            fg="#69717e",
            font=("Arial", 10),
        ).pack(side=tk.RIGHT)

    def _configure_styles(self) -> None:
        style = ttk.Style(self.window)
        style.configure(
            "Monitor.Treeview",
            background="#1c1f23",
            fieldbackground="#1c1f23",
            foreground="#e7eaf0",
            rowheight=31,
            borderwidth=0,
            relief=tk.FLAT,
            font=("Arial", 10),
        )
        style.map(
            "Monitor.Treeview",
            background=[("selected", "#315d8f")],
            foreground=[("selected", "#ffffff")],
        )
        style.configure(
            "Monitor.Treeview.Heading",
            background="#292d33",
            foreground="#aeb5c0",
            relief=tk.FLAT,
            padding=(8, 9),
            font=("Arial", 9, "bold"),
        )
        style.map("Monitor.Treeview.Heading", background=[("active", "#343941")])
        style.configure("Monitor.TEntry", fieldbackground="#17191d", foreground="#f4f6f8", padding=9, font=("Arial", 12))

    def _make_action_button(self, parent: tk.Widget, text: str, command) -> tk.Label:
        button = tk.Label(
            parent,
            text=text,
            bg="#2b3037",
            fg="#edf1f5",
            cursor="hand2",
            padx=16,
            pady=10,
            font=("Arial", 12, "bold"),
        )
        button.bind("<Button-1>", lambda _event: command())
        button.bind("<Enter>", lambda _event: button.configure(bg="#3a414a"))
        button.bind("<Leave>", lambda _event: button.configure(bg="#2b3037"))
        return button

    def _make_card(self, parent: tk.Widget, column: int, title: str, initial: str, accent: str) -> tk.StringVar:
        card = tk.Frame(parent, bg="#25282d", highlightthickness=1, highlightbackground="#30343b")
        card.grid(row=0, column=column, sticky="nsew", padx=(0 if column == 0 else 5, 0 if column == 3 else 5))
        tk.Frame(card, bg=accent, height=3).pack(fill=tk.X)
        body = tk.Frame(card, bg="#25282d", padx=15, pady=13)
        body.pack(fill=tk.BOTH, expand=True)
        tk.Label(body, text=title, bg="#25282d", fg="#8f96a3", font=("Arial", 11, "bold")).pack(anchor="w")
        value = tk.StringVar(value=initial)
        tk.Label(body, textvariable=value, bg="#25282d", fg="#f4f6f8", font=("Arial", 18, "bold")).pack(anchor="w", pady=(7, 0))
        return value

    def _start_worker(self) -> None:
        threading.Thread(target=self._worker_loop, name="system-monitor", daemon=True).start()

    def _worker_loop(self) -> None:
        collector = SystemUsageCollector()
        while not self._stop_event.is_set():
            try:
                result: SystemSnapshot | Exception = collector.collect()
            except Exception as exc:
                result = exc
            try:
                self._results.put_nowait(result)
            except queue.Full:
                try:
                    self._results.get_nowait()
                except queue.Empty:
                    pass
                self._results.put_nowait(result)
            self._refresh_event.wait(REFRESH_SECONDS)
            self._refresh_event.clear()
            while self._paused and not self._stop_event.is_set():
                self._refresh_event.wait(0.25)
                self._refresh_event.clear()

    def _poll_results(self) -> None:
        try:
            while True:
                result = self._results.get_nowait()
                if isinstance(result, Exception):
                    self.status_var.set(f"No se pudo actualizar: {result}")
                else:
                    self._last_snapshot = result
                    self._render_snapshot(result)
        except queue.Empty:
            pass
        if self.window.winfo_exists():
            self._after_id = self.window.after(200, self._poll_results)

    def _render_snapshot(self, snapshot: SystemSnapshot) -> None:
        self.cpu_value.set(f"{snapshot.cpu_percent:.1f} %")
        self.ram_value.set(f"{snapshot.ram_percent:.1f} %  ({snapshot.ram_used_gb * 1024:.1f} MB)")
        self.gpu_value.set(
            "N/D por proceso"
            if snapshot.gpu_memory_mb is None
            else _format_gpu_memory(snapshot.gpu_memory_mb)
        )
        self.process_value.set(str(snapshot.process_count))
        self.activity_dot.configure(fg="#ffb45e" if snapshot.process_access_limited else "#54d6a0")
        if snapshot.process_access_limited:
            detail = "El sistema ha limitado el acceso a la lista de procesos."
        else:
            gpu_system = "N/D" if snapshot.system_gpu_percent is None else f"{snapshot.system_gpu_percent:.1f}%"
            detail = (
                "Las tarjetas coinciden con la fila TOTAL. "
                f"Lectura del sistema: CPU {snapshot.system_cpu_percent:.1f}%, "
                f"RAM {snapshot.system_ram_percent:.1f}%, GPU {gpu_system}."
            )
        self.status_var.set(f"Actualizado cada 2 s. {detail}")
        self._render_processes()

    def _render_processes(self) -> None:
        if self._last_snapshot is None:
            return
        query = self.filter_var.get().strip().casefold()
        rows = [row for row in self._last_snapshot.processes if not query or query in row.name.casefold() or query == str(row.pid)]
        key_functions = {
            "name": lambda row: row.name.casefold(),
            "pid": lambda row: row.pid,
            "cpu": lambda row: row.cpu_percent,
            "ram": lambda row: row.ram_mb,
            "ram_percent": lambda row: row.ram_percent,
            "gpu": lambda row: -1.0 if row.gpu_mb is None else row.gpu_mb,
            "threads": lambda row: row.threads,
        }
        rows.sort(key=key_functions[self._sort_column], reverse=self._sort_reverse)
        self.process_table.set_rows(rows, self._last_snapshot.processes)

    def _change_sort(self, column: str) -> None:
        if self._sort_column == column:
            self._sort_reverse = not self._sort_reverse
        else:
            self._sort_column = column
            self._sort_reverse = column != "name"
        self._render_processes()

    def _toggle_pause(self) -> None:
        self._paused = not self._paused
        self.pause_button.configure(text="Reanudar" if self._paused else "Pausar")
        self.activity_dot.configure(fg="#ffb45e" if self._paused else "#54d6a0")
        self.status_var.set("Analisis pausado." if self._paused else "Analisis reanudado.")
        self._refresh_event.set()

    def _request_refresh(self) -> None:
        if self._paused:
            self._paused = False
            self.pause_button.configure(text="Pausar")
        self.status_var.set("Actualizando...")
        self.activity_dot.configure(fg="#65a9ff")
        self._refresh_event.set()


def _read_gpu_usage() -> tuple[float | None, dict[int, float]]:
    if shutil.which("nvidia-smi"):
        return _read_nvidia_usage()
    if platform.system() == "Darwin":
        return _read_apple_gpu_usage(), {}
    return None, {}


def _read_nvidia_usage() -> tuple[float | None, dict[int, float]]:
    try:
        gpu_result = subprocess.run(
            ["nvidia-smi", "--query-gpu=utilization.gpu", "--format=csv,noheader,nounits"],
            capture_output=True,
            text=True,
            timeout=1.5,
            check=True,
        )
        percentages = [float(value.strip()) for value in gpu_result.stdout.splitlines() if value.strip()]
        gpu_percent = sum(percentages) / len(percentages) if percentages else None

        process_result = subprocess.run(
            ["nvidia-smi", "--query-compute-apps=pid,used_memory", "--format=csv,noheader,nounits"],
            capture_output=True,
            text=True,
            timeout=1.5,
            check=True,
        )
        memory_by_pid: dict[int, float] = {}
        for line in process_result.stdout.splitlines():
            parts = [part.strip() for part in line.split(",")]
            if len(parts) == 2:
                memory_by_pid[int(parts[0])] = float(parts[1])
        return gpu_percent, memory_by_pid
    except (OSError, ValueError, subprocess.SubprocessError):
        return None, {}


def _read_apple_gpu_usage() -> float | None:
    # Apple does not expose reliable per-process GPU figures without privileged tools.
    try:
        result = subprocess.run(
            ["ioreg", "-r", "-c", "AGXAccelerator", "-d", "1"],
            capture_output=True,
            text=True,
            timeout=1.5,
            check=False,
        )
        matches = re.findall(r'"Device Utilization %"\s*=\s*(\d+)', result.stdout)
        return max(float(value) for value in matches) if matches else None
    except (OSError, ValueError, subprocess.SubprocessError):
        return None


_active_monitor: SystemMonitorWindow | None = None


def open_system_monitor(parent: tk.Misc | None) -> SystemMonitorWindow:
    global _active_monitor
    if parent is None:
        raise RuntimeError("No se encontro la ventana principal de IS-OS.")
    if _active_monitor is not None:
        try:
            if _active_monitor.window.winfo_exists():
                _active_monitor.show()
                return _active_monitor
        except tk.TclError:
            pass
    _active_monitor = SystemMonitorWindow(parent)
    _active_monitor.show()
    return _active_monitor
