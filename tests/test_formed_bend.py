"""python -m unittest discover tests"""
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
import formed_bend as fb


class FormedBend(unittest.TestCase):
    def test_hand_calculation(self):
        # x = 10 x 0.01 = 0.1, so 10 / (0.004 - 0.3 + 1) = 14.2045
        self.assertAlmostEqual(fb.released(10, 0.01), 14.20455, places=4)

    def test_tool_radius_gives_the_wanted_part(self):
        for strain in (0.002, 0.01, 0.03):
            for part in (0.5, 3, 12, 60):
                tool = fb.tool_radius(part, strain)
                self.assertAlmostEqual(fb.released(tool, strain) / part, 1, places=6)

    def test_test_piece_gives_the_sheet_back(self):
        for strain in (0.002, 0.005, 0.02):
            self.assertAlmostEqual(fb.strain_from_test(5, fb.released(5, strain)), strain, places=8)

    def test_larger_radius_springs_back_more(self):
        angles = [fb.plan(r, 0.25, 90, 36000 / 29e6 / 0.25)[1] for r in (0.25, 1, 3, 6, 12, 24)]
        self.assertEqual(angles, sorted(angles))

    def test_agrees_with_published_mild_steel_range(self):
        # Published rule for radius = thickness: about 0.5 to 1 degree at 90
        low, high, modulus = fb.MATERIALS["A36"]
        for strength in (low, high):
            load = fb.plan(0.125, 0.125, 90, strength / modulus / 0.125)[1]
            self.assertTrue(0.4 <= load - 90 <= 1.0, load)

    def test_elastic_sheet_springs_back_flat(self):
        self.assertEqual(fb.released(100, 0.005), float("inf"))

    def test_rejects_an_impossible_test(self):
        with self.assertRaises(ValueError):
            fb.strain_from_test(5, 4.9)


if __name__ == "__main__":
    unittest.main()
