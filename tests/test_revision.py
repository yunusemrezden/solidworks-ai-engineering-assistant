"""python -m unittest discover tests"""
import copy
import json
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
import revision as rv

OLD = json.loads((ROOT / "specs" / "B-007.json").read_text())


class Revision(unittest.TestCase):
    def test_no_change(self):
        new = copy.deepcopy(OLD)
        new["thickness"]["source"] = "asked again"      # a better source is not a revision
        self.assertEqual(rv.changes(OLD, new), [])

    def test_changed_added_and_removed(self):
        new = copy.deepcopy(OLD)
        was = new["width"]["value"]
        new["width"]["value"] = was + 1
        last = f"hole_{OLD['hole_count']}"
        del new[last]
        new["hole_count"] -= 1
        text = [rv.sentence(c) for c in rv.changes(OLD, new)]
        self.assertEqual(sorted(text), sorted([f"WIDTH WAS {was}", last.upper().replace("_", " ") + " REMOVED"]))
        self.assertEqual([rv.sentence(c) for c in rv.changes(new, OLD)][-1][-5:], "ADDED")

    def test_a_change_that_is_not_in_the_row_is_found(self):
        new = copy.deepcopy(OLD)
        new["width"]["value"] += 1
        new["thickness"]["value"] = 0.5
        found = rv.changes(OLD, new)
        self.assertEqual([c[0] for c in rv.not_mentioned(found, "width was 3")], ["thickness"])
        self.assertEqual(rv.not_mentioned(found, "WIDTH AND THICKNESS CHANGED"), [])


if __name__ == "__main__":
    unittest.main()
