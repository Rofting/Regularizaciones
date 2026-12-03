import sys
import tempfile
import unittest
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[1]
CORE_DIR = PROJECT_ROOT / "core"
if str(CORE_DIR) not in sys.path:
    sys.path.insert(0, str(CORE_DIR))

from consumption_charts import (
    FIVE_BAND_LABELS,
    consumption_band,
    household_bands,
    adaptive_step,
    consumption_bands,
    render_consumption_charts,
)


class ConsumptionChartsTest(unittest.TestCase):
    def test_assigns_ten_unit_neighbor_bands(self):
        self.assertEqual(((20.0, 30.0), 2), consumption_band(27.4))
        self.assertEqual(((0.0, 10.0), 0), consumption_band(0))
        self.assertEqual(
            ((0.0, 10.0), (10.0, 20.0), (20.0, 30.0),
             (30.0, 40.0), (40.0, float("inf"))),
            consumption_bands([2, 11, 27]),
        )
        self.assertEqual(("Muy bajo", "Bajo", "Medio", "Alto", "Muy alto"), FIVE_BAND_LABELS)

    def test_three_bands_use_the_same_population_for_every_home(self):
        for own, expected in ((30, 2), (10, 0), (None, None)):
            with self.subTest(own=own):
                bands = household_bands(own, [30, 10])
                self.assertEqual((12, 18), bands.limits)
                self.assertEqual((1, 0, 1), bands.counts)
                self.assertEqual(expected, bands.owner_index)
        different_period = household_bands(30, [30, 100, 150])
        self.assertNotEqual((12, 18), different_period.limits)
        self.assertEqual(0, different_period.owner_index)

    def test_band_edges_zeros_and_missing_readings(self):
        values = [0, 12, 18, None, -2, float('nan'), float('inf')]
        for value, expected in ((0, 0), (12, 1), (18, 2), (-2, None), (None, None)):
            bands = household_bands(value, values, step=6)
            self.assertEqual((1, 1, 1), bands.counts)
            self.assertEqual(expected, bands.owner_index)
        self.assertIsNone(household_bands(12, []).owner_index)
        self.assertEqual((2, 0, 0), household_bands(0, [0, 0]).counts)

    def test_renders_unavailable_comparison_when_there_are_no_valid_neighbors(self):
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "sin-vecinos.png"
            result = render_consumption_charts(
                target, owner_consumption=12, neighbor_consumptions=[], history=[]
            )
            self.assertEqual(target, result)
            self.assertGreater(target.stat().st_size, 1000)

    def test_history_panel_requires_two_valid_exercises(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "historico.png"
            args = dict(owner_consumption=30, neighbor_consumptions=[10, 30],
                        current_label="2026", panel="history")
            self.assertIsNone(render_consumption_charts(path, history=[("2025", None)], **args))
            self.assertFalse(path.exists())
            self.assertEqual(path, render_consumption_charts(path, history=[("2025", 20)], **args))

    def test_renders_two_panel_png(self):
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "consumo.png"
            result = render_consumption_charts(
                target, owner_consumption=27, neighbor_consumptions=[2, 6, 11, 27, 34],
                history=[("2024–25", 21), ("2025–26", 27)],
            )
            self.assertEqual(target, result)
            self.assertGreater(target.stat().st_size, 1000)


    def test_adaptive_step_spreads_high_consumptions_over_the_five_bands(self):
        values = [15 + index * 3.1 for index in range(40)]  # 15–136 m³
        step = adaptive_step(values)
        bands = consumption_bands(values, step=step)
        counts = [sum(low <= value < high for value in values) for low, high in bands]
        self.assertTrue(all(count > 0 for count in counts), counts)
        self.assertLess(max(counts), len(values) * 0.5)
        self.assertEqual(10.0, adaptive_step([]))
        self.assertEqual(1500.0, adaptive_step([800, 5800, 6000]))

    def test_renders_series_title_current_period_and_missing_owner(self):
        with tempfile.TemporaryDirectory() as directory:
            target = Path(directory) / "calefaccion.png"
            result = render_consumption_charts(
                target, owner_consumption=None, neighbor_consumptions=[800, 2400, 5100],
                history=[("2024-2025", 2900)], unit="kWh", title="Calefacción",
                current_label="2025-2026",
            )
            self.assertEqual(target, result)
            self.assertGreater(target.stat().st_size, 1000)

if __name__ == "__main__":
    unittest.main()
