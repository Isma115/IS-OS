from __future__ import annotations

import unittest
from unittest.mock import Mock

from command_palette.hotkey import GlobalRightShiftListener
from command_palette.ui import FloatingCommandWindow


class HotkeyTests(unittest.TestCase):
    def test_right_shift_press_triggers_once(self) -> None:
        triggered = []
        listener = GlobalRightShiftListener(lambda: triggered.append(True))

        listener._record_shift_press()

        self.assertEqual(len(triggered), 1)

    def test_each_right_shift_press_triggers(self) -> None:
        triggered = []
        listener = GlobalRightShiftListener(lambda: triggered.append(True))

        listener._record_shift_press()
        listener._record_shift_press()

        self.assertEqual(len(triggered), 2)

    def test_toggle_visibility_shows_hidden_window(self) -> None:
        window = Mock()
        window.state.return_value = "withdrawn"
        palette = FloatingCommandWindow.__new__(FloatingCommandWindow)
        palette.window = window
        palette.show = Mock()
        palette.hide = Mock()

        palette.toggle_visibility()

        palette.show.assert_called_once_with(bring_to_front=True)
        palette.hide.assert_not_called()

    def test_toggle_visibility_hides_visible_window(self) -> None:
        window = Mock()
        window.state.return_value = "normal"
        window.focus_displayof.return_value = object()
        palette = FloatingCommandWindow.__new__(FloatingCommandWindow)
        palette.window = window
        palette.show = Mock()
        palette.hide = Mock()

        palette.toggle_visibility()

        palette.hide.assert_called_once_with()
        palette.show.assert_not_called()

    def test_toggle_visibility_shows_inactive_window(self) -> None:
        window = Mock()
        window.state.return_value = "normal"
        window.focus_displayof.return_value = None
        palette = FloatingCommandWindow.__new__(FloatingCommandWindow)
        palette.window = window
        palette.show = Mock()
        palette.hide = Mock()

        palette.toggle_visibility()

        palette.show.assert_called_once_with(bring_to_front=True)
        palette.hide.assert_not_called()
