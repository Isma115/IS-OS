from __future__ import annotations

import unittest
from unittest.mock import patch

from command_palette.hotkey import GlobalRightShiftDoubleListener


class HotkeyTests(unittest.TestCase):
    def test_right_shift_double_press_triggers(self) -> None:
        triggered = []
        listener = GlobalRightShiftDoubleListener(lambda: triggered.append(True))

        with patch("command_palette.hotkey.time.monotonic", side_effect=(10.0, 10.2)):
            listener._record_shift_press()
            listener._record_shift_press()

        self.assertEqual(len(triggered), 1)

    def test_sequence_resets_when_another_key_is_pressed(self) -> None:
        triggered = []
        listener = GlobalRightShiftDoubleListener(lambda: triggered.append(True))

        with patch("command_palette.hotkey.time.monotonic", side_effect=(10.0, 10.2, 10.3)):
            listener._record_shift_press()
            listener._reset_sequence()
            listener._record_shift_press()

        self.assertEqual(triggered, [])
