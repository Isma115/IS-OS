from __future__ import annotations

import psutil


def application_ram_bytes(process: psutil.Process | None = None) -> int:
    """Return the RSS used by IS-OS and all of its current child processes."""

    root_process = process or psutil.Process()
    processes = [root_process]
    try:
        processes.extend(root_process.children(recursive=True))
    except (psutil.AccessDenied, psutil.NoSuchProcess, psutil.ZombieProcess, OSError):
        pass

    total = 0
    seen_pids: set[int] = set()
    for current in processes:
        try:
            if current.pid in seen_pids:
                continue
            seen_pids.add(current.pid)
            total += max(0, int(current.memory_info().rss))
        except (psutil.AccessDenied, psutil.NoSuchProcess, psutil.ZombieProcess, OSError):
            continue
    return total


def format_ram_bytes(value: int) -> str:
    value = max(0, value)
    if value >= 1024**3:
        return f"{value / (1024**3):.2f} GB"
    return f"{value / (1024**2):.1f} MB"
