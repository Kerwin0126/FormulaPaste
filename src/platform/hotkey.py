"""Experimental global hotkey manager using pynput."""

from __future__ import annotations

from typing import Callable

try:
    from pynput import keyboard
except ImportError:  # pragma: no cover
    keyboard = None


class GlobalHotkeyManager:
    """Manages an optional experimental global hotkey in a background listener thread."""

    DEFAULT_HOTKEY = "<ctrl>+<shift>+<alt>+v"
    DEFAULT_DISPLAY = "Ctrl+Shift+Alt+V"

    def __init__(self) -> None:
        self._listener = None
        self._active = False
        self._hotkey_str = self.DEFAULT_HOTKEY

    @property
    def is_available(self) -> bool:
        return keyboard is not None

    @property
    def is_active(self) -> bool:
        return self._active

    @property
    def current_hotkey(self) -> str:
        return self._hotkey_str

    def start(self, callback: Callable[[], None], hotkey: str | None = None) -> tuple[bool, str]:
        if keyboard is None:
            return False, "pynput 未安装，无法启用全局快捷键"

        self.stop()
        hk = hotkey or self._hotkey_str
        try:
            self._listener = keyboard.GlobalHotKeys({hk: callback})
            self._listener.daemon = True
            self._listener.start()
            self._hotkey_str = hk
            self._active = True
            return True, f"全局快捷键已启用 ({self.DEFAULT_DISPLAY})"
        except Exception as exc:
            self._listener = None
            self._active = False
            return False, f"注册快捷键失败: {exc}"

    def stop(self) -> None:
        if self._listener is not None:
            try:
                self._listener.stop()
            except Exception:
                pass
            self._listener = None
        self._active = False
