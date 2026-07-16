from __future__ import annotations

import ctypes
import platform
import threading
import time
from collections.abc import Callable


class GlobalRightShiftDoubleListener:
    def __init__(self, on_trigger: Callable[[], None], interval_seconds: float = 0.85) -> None:
        self._on_trigger = on_trigger
        self._interval_seconds = interval_seconds
        self._listener = None
        self._count = 0
        self._last_shift_at = 0.0

    def start(self) -> str | None:
        if platform.system() == "Darwin":
            trust_error = request_mac_accessibility_permission()
            if trust_error:
                return trust_error
            return self._start_macos_quartz()

        return self._start_pynput()

    def stop(self) -> None:
        if self._listener is not None:
            self._listener.stop()
            self._listener = None

    def _start_pynput(self) -> str | None:
        try:
            from pynput import keyboard
        except ImportError:
            return "No se encontro pynput. Instala dependencias con: pip install -r requirements.txt"

        shift_keys = {keyboard.Key.shift_r}

        def on_press(key) -> None:
            if key in shift_keys:
                self._record_shift_press()
                return

            self._count = 0
            self._last_shift_at = 0.0

        try:
            self._listener = keyboard.Listener(on_press=on_press)
            self._listener.daemon = True
            self._listener.start()
            return None
        except Exception as exc:
            self._listener = None
            return f"No se pudo iniciar el listener global: {exc}"

    def _start_macos_quartz(self) -> str | None:
        try:
            self._listener = _MacQuartzRightShiftListener(self._record_shift_press, self._reset_sequence)
            self._listener.start()
            return None
        except ImportError:
            self._listener = None
            return "No se encontro Quartz. Instala dependencias con: pip install pyobjc-framework-Quartz"
        except Exception as exc:
            self._listener = None
            return f"No se pudo iniciar el listener global de macOS: {exc}"

    def _record_shift_press(self) -> None:
        now = time.monotonic()
        if now - self._last_shift_at <= self._interval_seconds:
            self._count += 1
        else:
            self._count = 1
        self._last_shift_at = now

        if self._count >= 2:
            self._count = 0
            self._last_shift_at = 0.0
            self._on_trigger()

    def _reset_sequence(self) -> None:
        self._count = 0
        self._last_shift_at = 0.0


class _MacQuartzRightShiftListener:
    RIGHT_SHIFT_KEYCODES = {60}

    def __init__(self, on_shift_press: Callable[[], None], on_non_shift_modifier: Callable[[], None]) -> None:
        self._on_shift_press = on_shift_press
        self._on_non_shift_modifier = on_non_shift_modifier
        self._thread: threading.Thread | None = None
        self._run_loop = None
        self._tap = None
        self._source = None
        self._right_shift_pressed = False
        self._ready = threading.Event()
        self._startup_error: Exception | None = None

    def start(self) -> None:
        self._thread = threading.Thread(target=self._run, name="macos-quartz-hotkey", daemon=True)
        self._thread.start()
        if not self._ready.wait(timeout=1.5):
            raise TimeoutError("Quartz no inicializo el listener a tiempo")
        if self._startup_error is not None:
            raise self._startup_error

    def stop(self) -> None:
        try:
            if self._tap is not None:
                self._quartz.CGEventTapEnable(self._tap, False)
        except Exception:
            pass

        try:
            if self._run_loop is not None:
                self._quartz.CFRunLoopStop(self._run_loop)
        except Exception:
            pass

    def _run(self) -> None:
        try:
            import Quartz

            self._quartz = Quartz
            mask = Quartz.CGEventMaskBit(Quartz.kCGEventFlagsChanged)
            self._tap = Quartz.CGEventTapCreate(
                Quartz.kCGSessionEventTap,
                Quartz.kCGHeadInsertEventTap,
                Quartz.kCGEventTapOptionListenOnly,
                mask,
                self._callback,
                None,
            )
            if self._tap is None:
                raise RuntimeError("CGEventTapCreate devolvio None")

            self._source = Quartz.CFMachPortCreateRunLoopSource(None, self._tap, 0)
            self._run_loop = Quartz.CFRunLoopGetCurrent()
            Quartz.CFRunLoopAddSource(self._run_loop, self._source, Quartz.kCFRunLoopCommonModes)
            Quartz.CGEventTapEnable(self._tap, True)
            self._ready.set()
            Quartz.CFRunLoopRun()
        except Exception as exc:
            self._startup_error = exc
            self._ready.set()

    def _callback(self, proxy, event_type, event, refcon):
        try:
            return self._handle_event(event_type, event)
        except Exception:
            return event

    def _handle_event(self, event_type, event):
        quartz = self._quartz
        if event_type != quartz.kCGEventFlagsChanged:
            return event

        keycode = quartz.CGEventGetIntegerValueField(event, quartz.kCGKeyboardEventKeycode)
        flags = quartz.CGEventGetFlags(event)
        shift_down = bool(flags & quartz.kCGEventFlagMaskShift)

        if keycode in self.RIGHT_SHIFT_KEYCODES:
            if shift_down and not self._right_shift_pressed:
                self._on_shift_press()
            self._right_shift_pressed = shift_down
            return event

        self._on_non_shift_modifier()
        return event


def request_mac_accessibility_permission() -> str | None:
    if platform.system() != "Darwin":
        return None

    try:
        app_services = ctypes.cdll.LoadLibrary(
            "/System/Library/Frameworks/ApplicationServices.framework/ApplicationServices"
        )
    except Exception:
        return None

    trusted = _is_mac_process_trusted(app_services)
    if trusted:
        return None

    prompted = _prompt_for_mac_accessibility(app_services)
    if not prompted:
        return (
            "macOS no ha concedido permisos de accesibilidad y no se pudo abrir "
            "automaticamente el dialogo de permisos. Activalos en Ajustes del Sistema "
            "> Privacidad y seguridad > Accesibilidad."
        )
    return (
        "macOS ha solicitado permisos de accesibilidad para este proceso. "
        "Aceptalos en Ajustes del Sistema > Privacidad y seguridad > Accesibilidad "
        "y reinicia la aplicacion si el listener global aun no responde."
    )


def _is_mac_process_trusted(app_services) -> bool:
    app_services.AXIsProcessTrusted.restype = ctypes.c_bool
    return bool(app_services.AXIsProcessTrusted())


def _prompt_for_mac_accessibility(app_services) -> bool:
    try:
        core_foundation = ctypes.cdll.LoadLibrary(
            "/System/Library/Frameworks/CoreFoundation.framework/CoreFoundation"
        )
        prompt_key = ctypes.c_void_p.in_dll(app_services, "kAXTrustedCheckOptionPrompt")
        true_value = ctypes.c_void_p.in_dll(core_foundation, "kCFBooleanTrue")

        core_foundation.CFDictionaryCreateMutable.argtypes = [
            ctypes.c_void_p,
            ctypes.c_long,
            ctypes.c_void_p,
            ctypes.c_void_p,
        ]
        core_foundation.CFDictionaryCreateMutable.restype = ctypes.c_void_p
        core_foundation.CFDictionarySetValue.argtypes = [
            ctypes.c_void_p,
            ctypes.c_void_p,
            ctypes.c_void_p,
        ]
        core_foundation.CFRelease.argtypes = [ctypes.c_void_p]

        options = core_foundation.CFDictionaryCreateMutable(None, 0, None, None)
        if not options:
            return False

        try:
            core_foundation.CFDictionarySetValue(options, prompt_key, true_value)
            app_services.AXIsProcessTrustedWithOptions.argtypes = [ctypes.c_void_p]
            app_services.AXIsProcessTrustedWithOptions.restype = ctypes.c_bool
            app_services.AXIsProcessTrustedWithOptions(options)
            return True
        finally:
            core_foundation.CFRelease(options)
    except Exception:
        return False
