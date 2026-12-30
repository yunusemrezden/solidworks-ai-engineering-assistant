"""python -m unittest discover tests"""
import json
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
import make_bracket as mb


def spec(name):
    return json.loads((ROOT / "specs" / f"{name}.json").read_text())


class Numbers(unittest.TestCase):
    def test_fractions_and_decimals(self):
        self.assertEqual(mb.numbers_in("1 1/2 wide, 3/16 thick, .25 and 4"), {1.5, 0.1875, 0.25, 4.0})


class Distrust(unittest.TestCase):
    def test_invented_value_is_not_confirmed(self):
        s = spec("B-007")
        s["thickness"]["value"] = 0.25  # the request says 3/16
        s["request"] = s["request"].replace("1/4", "quarter inch")
        self.assertIn("thickness", mb.distrust(s, s["request"]))
        self.assertEqual(s["thickness"]["status"], "guessed")

    def test_stated_values_stay_confirmed(self):
        s = spec("B-007")
        changed = mb.distrust(s, s["request"])
        for name in ("thickness", "inside_radius", "width", "legs", "bends"):
            self.assertNotIn(name, changed)


class Material(unittest.TestCase):
    def test_invented_material_is_not_confirmed(self):
        s = spec("B-007")
        self.assertNotIn("material", mb.distrust(s, s["request"]))
        s["material"]["value"] = "304"
        self.assertIn("material", mb.distrust(s, s["request"]))
        self.assertEqual(s["material"]["status"], "guessed")

    def test_material_is_optional(self):
        s = spec("B-005")
        self.assertNotIn("material", [name for name, _, _ in mb.entries(s)])


class Review(unittest.TestCase):
    def test_no_means_no(self):
        s = spec("L-003")
        self.assertFalse(mb.review(s, ask=lambda q: ""))
        self.assertEqual(s["thickness"]["status"], "guessed")

    def test_a_scaled_size_needs_the_same_approval(self):
        s = spec("L-001")
        s["base_width"]["status"] = "scaled"
        self.assertFalse(mb.review(s, ask=lambda q: ""))
        self.assertTrue(mb.review(s, ask=lambda q: "y"))
        self.assertEqual(s["base_width"]["status"], "confirmed")
        self.assertIn("was scaled", s["base_width"]["source"])

    def test_weldment_sizes_are_checked_against_the_request(self):
        s = spec("W-001")
        self.assertEqual(mb.distrust(s, s["request"]), [])
        s["plate_5"]["dz"] = 7.1
        self.assertEqual(mb.distrust(s, s["request"]), ["plate_5"])

    def test_weldment_with_a_gap_stops(self):
        s = spec("W-001")
        s["plate_5"].update(y=0.3, z=-7.7, dz=6.9)
        with self.assertRaises(mb.SpecError):
            mb.review(s, ask=lambda q: "y")

    def test_yes_records_the_approval(self):
        s = spec("L-003")
        self.assertTrue(mb.review(s, ask=lambda q: "y"))
        self.assertEqual(s["thickness"]["status"], "confirmed")
        self.assertIn("approved by engineer", s["thickness"]["source"])


class Form(unittest.TestCase):
    def test_all_examples_are_valid_forms(self):
        for path in (ROOT / "specs").glob("*.json"):
            mb.entries(json.loads(path.read_text()))

    def test_bad_forms_stop(self):
        for change in ({"units": "mm"}, {"part_type": "box"}, {"part_id": "a/b"}, {"legs": None}, {"hole_count": 99}):
            with self.assertRaises(mb.SpecError):
                mb.entries({**spec("B-007"), **change})

    def test_answer_with_text_around_json(self):
        self.assertEqual(mb.find_json('Here you go:\n```json\n{"a": 1}\n```'), {"a": 1})
        with self.assertRaises(mb.SpecError):
            mb.find_json("I cannot do that")

    def test_a_wrong_form_goes_back_with_the_reason(self):
        good = spec("B-007")
        bad = {k: v for k, v in good.items() if k != "legs"}
        asked = []

        def ai(question):
            asked.append(question)
            return json.dumps(bad if len(asked) == 1 else good)

        self.assertEqual(mb.ask_until_valid(ai, "PROMPT", "text")["legs"], good["legs"])
        self.assertEqual(len(asked), 2)
        self.assertIn("legs is missing", asked[1])

    def test_it_stops_after_three_answers(self):
        asked = []
        with self.assertRaises(mb.SpecError):
            mb.ask_until_valid(lambda q: asked.append(q) or "sorry", "PROMPT", "text")
        self.assertEqual(len(asked), 3)


if __name__ == "__main__":
    unittest.main()
