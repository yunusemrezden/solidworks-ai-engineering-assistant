"""python -m unittest discover tests"""
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
import bend_table as bt

ROW = {"material": "A36", "thickness": 0.25, "radius": 0.25, "method": "air", "die": 2, "k_factor": 0.44,
       "bend_to_for_90": 91, "date": "2026-01-10", "source": "test strips"}


class BendTable(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.path = Path(self.temp.name) / "settings" / "table.csv"
        bt.add(ROW, self.path)

    def tearDown(self):
        self.temp.cleanup()

    def test_finds_the_row(self):
        row = bt.find(bt.read(self.path), "a36", 0.25, 0.25)
        self.assertEqual(row["k_factor"], "0.44")

    def test_never_uses_the_nearest_row(self):
        for change in ((0.1875, 0.25), (0.25, 0.375)):
            with self.assertRaisesRegex(bt.TableError, "no row"):
                bt.find(bt.read(self.path), "A36", *change)

    def test_two_dies_need_an_answer(self):
        bt.add({**ROW, "die": 1.5, "k_factor": 0.42}, self.path)
        with self.assertRaisesRegex(bt.TableError, "Name the method"):
            bt.find(bt.read(self.path), "A36", 0.25, 0.25)
        self.assertEqual(bt.find(bt.read(self.path), "A36", 0.25, 0.25, die=1.5)["k_factor"], "0.42")

    def test_the_newest_measurement_wins(self):
        bt.add({**ROW, "date": "2026-06-10", "source": "again"}, self.path)
        self.assertEqual(bt.find(bt.read(self.path), "A36", 0.25, 0.25)["source"], "again")

    def test_old_values_warn(self):
        self.assertEqual(bt.warnings(ROW, date(2026, 6, 1)), [])
        self.assertEqual(len(bt.warnings(ROW, date(2027, 6, 1))), 1)

    def test_bad_rows_stop(self):
        for change in ({"k_factor": 0.7}, {"source": " "}, {"method": "hammer"}, {"thickness": 0},
                       {"bend_to_for_90": 88}, {"date": "yesterday"}):
            with self.assertRaises(bt.TableError):
                bt.add({**ROW, **change}, self.path)


if __name__ == "__main__":
    unittest.main()
