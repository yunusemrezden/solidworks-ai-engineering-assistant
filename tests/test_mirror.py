"""python -m unittest discover tests"""
import json
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
import mirror
import weldment as w


def load(name):
    return json.loads((ROOT / "specs" / f"{name}.json").read_text(encoding="utf-8"))


class Mirror(unittest.TestCase):
    def test_every_corner_is_the_mirror_image(self):
        for name in ("W-001", "W-002", "W-005", "W-006", "W-007", "W-009"):
            for k, axis in enumerate("xyz"):
                one, two = w.plan(load(name))["plates"], w.plan(mirror.mirror(load(name), "M", axis))["plates"]
                for p, q in zip(one, two):
                    for g, h in zip(p.legs, q.legs):
                        lo, hi = list(g.lo), list(g.hi)
                        lo[k], hi[k] = -g.hi[k], -g.lo[k]
                        for a, b in zip(lo + hi, h.lo + h.hi):
                            self.assertAlmostEqual(a, b, 5)
                    self.assertAlmostEqual(p.volume(), q.volume(), 6)

    def test_twice_is_the_first_form_again(self):
        first = load("W-006")
        back = mirror.mirror(mirror.mirror(first, "M"), "W-006")
        for name in first:
            if name != "request":
                self.assertEqual({k: v for k, v in first[name].items()} if isinstance(first[name], dict) else first[name],
                                 back[name])

    def test_a_bent_piece_of_the_other_hand_is_another_piece(self):
        left, right = w.plan(load("W-007"))["plates"], w.plan(load("W-008"))["plates"]
        self.assertNotEqual(w.shape(left[0]), w.shape(right[0]))
        self.assertEqual(w.shape(left[1]), w.shape(right[1]))       # the flat stiffener fits both

    def test_the_stored_form_is_what_the_tool_makes(self):
        self.assertEqual(mirror.mirror(load("W-007"), "W-008"), load("W-008"))


if __name__ == "__main__":
    unittest.main()
