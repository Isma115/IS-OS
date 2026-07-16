import unittest

from addons.system_monitor.monitor_window import (
    ProcessUsage,
    _calculate_process_totals,
    _gpu_memory_level,
    _percentage_level,
)


class SystemMonitorColorTests(unittest.TestCase):
    def test_percentage_color_ranges(self):
        self.assertEqual(_percentage_level(0), "normal")
        self.assertEqual(_percentage_level(24.9), "normal")
        self.assertEqual(_percentage_level(25), "yellow")
        self.assertEqual(_percentage_level(49.9), "yellow")
        self.assertEqual(_percentage_level(50), "red")
        self.assertEqual(_percentage_level(79.9), "red")
        self.assertEqual(_percentage_level(80), "maroon")
        self.assertEqual(_percentage_level(150), "maroon")

    def test_gpu_memory_color_ranges(self):
        self.assertEqual(_gpu_memory_level(None), "normal")
        self.assertEqual(_gpu_memory_level(255.9), "normal")
        self.assertEqual(_gpu_memory_level(256), "yellow")
        self.assertEqual(_gpu_memory_level(1024), "red")
        self.assertEqual(_gpu_memory_level(4096), "maroon")

    def test_process_totals_are_exact_sum_of_rows(self):
        rows = (
            ProcessUsage("A", 1, 4.5, 100.0, 1.0, 256.0, 3),
            ProcessUsage("B", 2, 2.5, 50.0, 0.5, 128.0, 2),
        )
        totals = _calculate_process_totals(rows)
        self.assertEqual(totals.cpu_percent, 7.0)
        self.assertEqual(totals.ram_mb, 150.0)
        self.assertEqual(totals.ram_percent, 1.5)
        self.assertEqual(totals.gpu_mb, 384.0)
        self.assertEqual(totals.threads, 5)


if __name__ == "__main__":
    unittest.main()
