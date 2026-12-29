"""python -m unittest discover tests"""
import json
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
import calibrate
import verify_results


class Calibrate(unittest.TestCase):
    def test_finds_the_k_factor_of_a_known_part(self):
        # The flat length comes from the checked bracket calculation, for several angles
        for angle in (30, 90, 120):
            spec = json.loads((ROOT / "specs" / "B-013.json").read_text())
            spec["bends"]["value"] = f"+{angle}"
            spec["k_factor"]["value"] = 0.41
            flat = verify_results.expected_bent(spec)["drawing_flat_length"]
            # A left bend has side A outside, so both legs are outside lengths
            self.assertAlmostEqual(calibrate.k_factor(0.125, 0.125, flat, 2, 2, angle), 0.41, places=9)

    def test_springback(self):
        self.assertAlmostEqual(calibrate.bend_to(45, 92, 90), 46)

    def test_impossible_measurement_is_reported(self):
        args = "--thickness 0.125 --radius 0.125 --blank 4.5 --leg1 2 --leg2 2 --measured 90".split()
        self.assertEqual(calibrate.main(args), 1)


if __name__ == "__main__":
    unittest.main()
