from __future__ import annotations

import unittest
from unittest.mock import Mock

from command_palette.resource_usage import application_ram_bytes, format_ram_bytes


class ResourceUsageTests(unittest.TestCase):
    def test_application_ram_includes_root_and_recursive_children_once(self) -> None:
        root = Mock()
        root.pid = 10
        root.memory_info.return_value.rss = 40 * 1024**2

        child = Mock()
        child.pid = 20
        child.memory_info.return_value.rss = 25 * 1024**2
        root.children.return_value = [child, child]

        self.assertEqual(application_ram_bytes(root), 65 * 1024**2)
        root.children.assert_called_once_with(recursive=True)

    def test_ram_formatter_uses_mb_and_gb(self) -> None:
        self.assertEqual(format_ram_bytes(80 * 1024**2), "80.0 MB")
        self.assertEqual(format_ram_bytes(1536 * 1024**2), "1.50 GB")


if __name__ == "__main__":
    unittest.main()
