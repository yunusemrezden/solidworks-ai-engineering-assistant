"""python -m unittest discover tests"""
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
import hole_chain as hc


class HoleChain(unittest.TestCase):
    def test_sizes(self):
        for text, want in (("12.5", 12.5), ("3/8", .375), ("1 1/2", 1.5), ("1-1/2", 1.5), ("2'", 24),
                           ("2'-6", 30), ("2'-6 1/2\"", 30.5), ("0'-3/4", .75), ("5'-0\"", 60)):
            self.assertAlmostEqual(hc.inches(text), want, msg=text)
        for text in ("", "abc", "1/0", "2'-x"):
            with self.assertRaises(hc.ChainError):
                hc.inches(text)

    def test_spaces_not_holes(self):
        places, length = hc.chain("1.5, 3@6, 1.5")
        self.assertEqual(places, [1.5, 7.5, 13.5, 19.5])     # 3 spaces, 4 holes
        self.assertEqual(length, 21)

    def test_compare_names_the_holes(self):
        self.assertEqual(hc.compare([3, 9, 15], [3, 9.001, 21]), ([15], [21]))
        self.assertEqual(hc.compare([3, 3], [3]), ([3], []))   # one hole cannot count twice

    def test_reads_a_laser_file(self):
        rows = ["0", "LINE", "8", "CUT", "10", "5", "20", "1", "11", "29", "21", "9",
                "0", "LINE", "8", "ETCH", "10", "0", "20", "0", "11", "1", "21", "1"]
        for x, y in ((8, 3), (20, 3), (20, 7)):
            rows += ["0", "CIRCLE", "8", "CUT", "10", str(x), "20", str(y), "40", "0.4"]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "a.dxf"
            path.write_text("\n".join(rows + ["0", "EOF"]))
            self.assertEqual(hc.dxf_holes(path, "y=2"), ([3, 15], 24))
            self.assertEqual(hc.dxf_holes(path, "x=15"), ([2, 6], 8))


if __name__ == "__main__":
    unittest.main()
