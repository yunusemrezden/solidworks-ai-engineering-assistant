import json
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
import bend_room as br
import make_bracket as mb


class Offset(unittest.TestCase):
    def test_hand_calculation(self):
        # 1.25 high, 1/4 thick, 1/4 radius: 1.25 - 2 x (0.25 + 0.25) = 0.25
        leg = br.legs_between(0.25, 0.25, [2, 1.0, 2], [90, -90])[0]
        self.assertAlmostEqual(leg["straight"], 0.25)
        self.assertTrue(leg["offset"])

    def test_both_directions_give_the_same_height(self):
        # The leg is on the other face when the first bend turns right
        a = br.legs_between(0.25, 0.25, [2, 1.0, 2], [90, -90])[0]
        b = br.legs_between(0.25, 0.25, [2, 1.0, 2], [-90, 90])[0]
        self.assertAlmostEqual(a["straight"], b["straight"])

    def test_the_proposed_radius_really_fits(self):
        leg = br.legs_between(0.125, 0.25, [2, 0.8, 2], [90, -90])[0]
        self.assertLess(leg["straight"], leg["needed"])
        self.assertEqual(br.problems(0.125, leg["largest_radius"], [2, 0.8, 2], [90, -90]), [])
        self.assertTrue(br.problems(0.125, leg["largest_radius"] + 0.001, [2, 0.8, 2], [90, -90]))

    def test_offset_names_the_die(self):
        text = br.problems(0.25, 0.25, [2, 0.8, 2], [90, -90])[0]
        self.assertIn("joggle", text)
        self.assertNotIn("joggle", br.problems(0.25, 0.25, [2, 1.2, 2], [90, 90])[0])


class Forms(unittest.TestCase):
    def test_every_built_example_has_room(self):
        for path in (ROOT / "specs").glob("B-*.json"):
            spec = json.loads(path.read_text())
            if spec["part_id"] != "B-014":
                self.assertEqual(br.check(spec), [], spec["part_id"])

    def test_example_stops_before_solidworks(self):
        spec = json.loads((ROOT / "specs" / "B-014.json").read_text())
        with self.assertRaises(mb.SpecError):
            mb.review(spec, ask=lambda q: "y")


if __name__ == "__main__":
    unittest.main()
