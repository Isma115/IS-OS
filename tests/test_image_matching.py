from __future__ import annotations

import unittest
import tempfile
from pathlib import Path
from unittest.mock import patch

import cv2
import numpy as np

from command_palette.image_matching import ImageMatch, click_image_on_screen, find_template


class FakeMouse:
    def __init__(self) -> None:
        self._position = (0, 0)
        self.clicks = []

    @property
    def position(self):
        return self._position

    @position.setter
    def position(self, value):
        self._position = value

    def click(self, button, clicks):
        self.clicks.append((button, clicks))


class ImageMatchingTests(unittest.TestCase):
    def test_find_template_returns_center_and_high_confidence(self) -> None:
        template = np.zeros((20, 30, 3), dtype=np.uint8)
        cv2.rectangle(template, (2, 2), (27, 17), (255, 255, 255), 2)
        cv2.line(template, (2, 17), (27, 2), (80, 180, 20), 2)
        screen = np.zeros((120, 160, 3), dtype=np.uint8)
        screen[40:60, 70:100] = template

        match = find_template(screen, template)

        self.assertGreaterEqual(match.score, 0.99)
        self.assertEqual((match.center_x, match.center_y), (85, 50))
        self.assertEqual(match.scale, 1.0)

    def test_click_image_moves_pointer_and_clicks_scaled_position(self) -> None:
        mouse = FakeMouse()
        screen = np.zeros((200, 400, 3), dtype=np.uint8)
        template = np.zeros((20, 30, 3), dtype=np.uint8)

        with tempfile.TemporaryDirectory() as directory:
            template_path = Path(directory) / "template.png"
            template_path.write_bytes(b"template")
            with patch("command_palette.image_matching._capture_screen_macos"), patch(
                "command_palette.image_matching._read_images",
                return_value=(screen, template, cv2),
            ), patch(
                "command_palette.image_matching.find_template",
                return_value=ImageMatch(100, 50, 0.9, 1.0),
            ):
                match = click_image_on_screen(
                    template_path,
                    confidence=0.5,
                    mouse=mouse,
                    logical_screen_size=(200, 100),
                    button="left",
                    clicks=1,
                )

        self.assertEqual(match.center_x, 100)
        self.assertEqual(mouse.position, (50, 25))
        self.assertEqual(mouse.clicks, [("left", 1)])
