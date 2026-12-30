"""python -m unittest discover tests

Writes the files of a run without CAD, then damages them one at a time.
The check must accept the clean run and catch every damage.
"""
import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
import verify_weldment as check
import weldment

SPEC = json.loads((ROOT / "specs" / "W-001.json").read_text())
RAIL = json.loads((ROOT / "specs" / "W-005.json").read_text())
GUSSET = json.loads((ROOT / "specs" / "W-009.json").read_text())
POST = json.loads((ROOT / "specs" / "W-006.json").read_text())


def free_place(p):
    """Place and height of the name, in the directions of the view."""
    lines = [(*check.view_of(p, a), *check.view_of(p, b)) for a, b in p.etch + p.bend_lines()]
    holes = [(*check.view_of(p, (u, v)), d / 2) for u, v, d in p.holes]
    c1, c2 = check.view_of(p, (p.lo[p.u], p.lo[p.v])), check.view_of(p, (p.hi[p.u], p.hi[p.v]))
    x1, x2, y1, y2 = *sorted((c1[0], c2[0])), *sorted((c1[1], c2[1]))
    corners = [check.view_of(p, q) for q in p.outline()]
    lines += [(*a, *b) for a, b in zip(corners, corners[1:] + corners[:1])]
    for high in (0.5, 0.375, 0.25):
        best = max((check.text_room(p.name, x, y, high, lines, holes), x, y, high)
                   for x in (x1 + (x2 - x1) * i / 20 for i in range(1, 20))
                   for y in (y1 + (y2 - y1) * j / 20 for j in range(1, 20))
                   if 0.375 * high * len(p.name) < min(x - x1, x2 - x)) if 0.75 * high * len(p.name) < (x2 - x1) * .9 else (0,)
        if best[0] >= 0.3:
            break
    return best[1:]


def fake_run(folder, spec=SPEC):
    plan = weldment.plan(spec)
    rows = []
    for p in plan["plates"]:
        volume = p.volume()
        rows.append(["PLATE", p.number, p.item, p.name, p.axis, p.etch_side, *p.lo, *p.hi, f"{volume:.4f}"])
        for g in p.legs:
            for u, v, d in g.holes:
                at = [0, 0, 0]
                at[g.u], at[g.v] = u, v
                rows.append(["HOLE", p.number, *at, d, g.axis])
        if p.bent:
            lo, hi = check.folded_box(p)
            rows += [["FIXED", p.number, p.fixed.number], ["FOLDED", p.number, *lo, *hi]]
            rows += [["BEND", p.number, *b.centre, q] for b in p.bends for q in (p.radius, p.radius + p.thickness)]
    rows += [["BOM", r["item"], r["name"], r["description"], r["qty"]] for r in plan["parts_list"]]
    rows.append(["EXPLODED", "V"])
    rows.append(["VIEW", "ASSEMBLY", "V", "*Isometric", 5, 6, 0.125])
    rows += [["NOTE", "", 1, 1, f"BALLOON {r['item']}"] for r in plan["parts_list"]]
    for box in plan["boxes"]:
        p = plan["plates"][box["plate"] - 1]
        look, _ = check.SEEN[p.axis, p.etch_side or 1]
        lines = [(*check.view_of(p, a), *check.view_of(p, b)) for a, b in p.etch]
        ends = [check.view_of(p, (p.lo[p.u], p.lo[p.v])), check.view_of(p, (p.hi[p.u], p.hi[p.v]))]
        x1, x2, y1, y2 = *sorted((ends[0][0], ends[1][0])), *sorted((ends[0][1], ends[1][1]))
        scale, pos, origin = 0.125, (5, 9), (5 - 1.5, 9 - 0.7)
        rows += [["VIEW", "PLATES 1", f"PIECE {box['name']}", look, *pos, scale], ["SHOWN", 1]]
        dx, dy = (pos[0] - origin[0]) / scale, (pos[1] - origin[1]) / scale
        rows += [["LINE", "ETCH", a - dx, b - dy, c - dx, d - dy] for a, b, c, d in lines]
        bends = [(*check.view_of(p, a), *check.view_of(p, b)) for a, b in p.bend_lines()]
        rows += [["LINE", "BEND", a - dx, b - dy, c - dx, d - dy] for a, b, c, d in bends]
        rows.append(["ORIGIN", *origin])
        rows += [["NOTE", "ETCH", 1, 1, t] for t in [m[0] for m in p.marks] + [p.name]]
        text = "/".join(box["text"])
        for u, v, d in p.holes:
            a, b = check.view_of(p, (u, v))
            text += f"/Ø{d:.3f}  X {a - x1:.3f}  Y {b - y1:.3f}"
        for (hu, hv), c in p.clips.items():
            a, b = check.view_of(p, (p.hi[p.u] if hu else p.lo[p.u], p.hi[p.v] if hv else p.lo[p.v]))
            text += f"/CUT {'LOWER' if b == y1 else 'UPPER'} {'LEFT' if a == x1 else 'RIGHT'} CORNER {c:.3f} x 45\u00b0"
        for n, (bend, (a, b, c, d)) in enumerate(zip(p.bends, bends), 1):
            place = f"X {a - x1:.3f}" if a == c else f"Y {b - y1:.3f}"
            text += f"/BEND {n}: {place}  {'UP' if p.bend_is_up(bend) else 'DOWN'} 90\u00b0  R {p.radius:.3f}/K {p.k_factor:.3f}"
        note = ["NOTE", "", 11, 10, text]
        rows += [["DIM", x2 - x1, "False"], ["DIM", y2 - y1, "False"]]
        lo, hi = check.folded_box(p) if p.bent else (p.lo, p.hi)
        run = p.run if p.bent else p.v if hi[p.v] - lo[p.v] > hi[p.u] - lo[p.u] else p.u
        name = f"{'FOLDED' if p.bent else 'EDGE'} {box['name']}"
        rows.append(["VIEW", "PLATES 1", name, check.SEEN[run, 1][0], 9, 9, scale])
        rows += [["SHOWN", 1], note]
        rows += [["DIM", hi[k] - lo[k], "False"] for k in range(3) if k != run]

        dxf = ["0", "LAYER", "2", "CUT", "62", "7", "0", "LAYER", "2", "ETCH", "62", "2"]
        corners = [check.view_of(p, q) for q in p.outline()]
        outline = [(*a, *b) for a, b in zip(corners, corners[1:] + corners[:1])]
        for layer, some in (("CUT", outline), ("ETCH", lines)):
            for q in some:
                dxf += ["0", "LINE", "8", layer]
                for code, value in zip(("10", "20", "11", "21"), q):
                    dxf += [code, f"{value:.6f}"]
        for u, v, d in p.holes:
            a, b = check.view_of(p, (u, v))
            dxf += ["0", "CIRCLE", "8", "CUT", "10", str(a), "20", str(b), "40", str(d / 2)]
        place = [(m[0], *check.view_of(p, m[1:]), 0.5) for m in p.marks] + [(p.name, *free_place(p))]
        for name, a, b, high in place:
            dxf += ["0", "TEXT", "8", "ETCH", "40", str(high), "1", name, "11", str(a), "21", str(b)]
        (folder / f"{spec['part_id']}_{box['name']}.dxf").write_text("\n".join(dxf + ["0", "EOF"]) + "\n")
    rows.append(["END", "True", ""])
    (folder / f"{spec['part_id']}_weldment.csv").write_text(
        "\n".join(",".join(map(str, r)) for r in rows) + "\n", encoding="cp1252")


class VerifyWeldment(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.folder = Path(self.temp.name)
        for spec in (SPEC, RAIL, POST, GUSSET):
            fake_run(self.folder, spec)

    def tearDown(self):
        self.temp.cleanup()

    def damage(self, name, old, new, spec=SPEC):
        path = self.folder / name
        text = path.read_text(encoding="cp1252")
        self.assertIn(old, text)
        path.write_text(text.replace(old, new, 1), encoding="cp1252")
        errors = check.check(spec, self.folder)
        path.write_text(text, encoding="cp1252")
        return errors

    def test_clean_run(self):
        for spec in (SPEC, RAIL, POST, GUSSET):
            self.assertEqual(check.check(spec, self.folder), [])

    def test_every_damage_is_caught(self):
        run, base = "W-001_weldment.csv", "W-001_W-001-1_1.dxf"
        cases = [
            (run, "PLATE,5,3,W-001-3,0,0,6.0", "PLATE,5,3,W-001-3,0,0,6.01"),
            (run, "PLATE,1,1,W-001-1_1,1,1", "PLATE,1,1,W-001-1_1,1,-1"),
            (run, "HOLE,1,3.0,0,-2.0", "HOLE,1,3.0,0,-2.1"),
            (run, "HOLE,1,15.0,0,-2.0,0.813,1\n", ""),
            (run, "BOM,3,W-001-3,1/4 RIB,3", "BOM,3,W-001-3,1/4 RIB,2"),
            (run, "BALLOON 2", "BALLOON 3"),
            (run, "EXPLODED,V", "HIDDEN,V"),
            (run, "*Top", "*Bottom"),
            (run, "QTY: 1*2 =2", "QTY: 1*2 =4"),
            (run, "QTY: 3*2 =6", "QTY: 3*2 =3"),
            (run, "LINE,ETCH,", "LINE,,"),
            (run, "NOTE,ETCH,1,1,AA", "NOTE,ETCH,1,1,BB"),
            (run, "DIM,24.0,False", "DIM,24.0,True"),
            (run, "DIM,24.0,False", "DIM,23.0,False"),
            (run, "X 3.000", "X 3.100"),
            (run, "END,True", "END,False"),
            (run, "EDGE W-001-3", "PIECE V"),
            (run, "DIM,0.25,False", "DIM,0.375,False"),
            (base, "62\n2", "62\n1"),
            (base, "LINE\n8\nETCH", "LINE\n8\nCUT"),
            (base, "LINE\n8\nCUT", "LINE\n8\nETCH"),
            (base, "TEXT\n8\nETCH", "TEXT\n8\nCUT"),
            (base, "0.4065", "0.5"),
            (base, "1\nAA", "1\nBB"),
        ]
        for name, old, new in cases:
            with self.subTest(f"{old!r} -> {new!r}"):
                self.assertNotEqual(self.damage(name, old, new), [])

    def test_every_damage_of_a_bent_piece_is_caught(self):
        run, rail, post = "W-005_weldment.csv", "W-005_W-005-1_1.dxf", "W-006_weldment.csv"
        cases = [
            (RAIL, run, "FIXED,1,2", "FIXED,1,1"),
            (RAIL, run, "FOLDED,1,0.0,-0.25", "FOLDED,1,0.0,-0.27"),
            (RAIL, run, "BEND,1,0.0,0.25,0.25,0.25", "BEND,1,0.0,0.25,0.25,0.3"),
            (RAIL, run, "HOLE,1,5.0,5.25,0,0.531,2", "HOLE,1,5.0,5.25,0,0.531,1"),
            (RAIL, run, "UP 90", "DOWN 90"),
            (RAIL, run, "Y 4.032", "Y 4.232"),
            (RAIL, run, "K 0.434", "K 0.500"),
            (RAIL, run, "LINE,BEND", "LINE,ETCH"),
            (RAIL, run, "DIM,6.25", "DIM,6.0"),
            (RAIL, run, "PLATES 1,FOLDED W-005-1_2", "PLATES 1,PIECE V"),
            (RAIL, run, "SHOWN,1", "SHOWN,3"),
            (RAIL, run, "PART: W-005-1_1", "PART: W-005-3_1"),
            (RAIL, rail, "-4.063", "-4.0"),
            (POST, post, "DOWN 90", "UP 90"),
            (POST, post, "PLATE,3,3,W-006-3", "PLATE,3,4,W-006-4"),
            (POST, post, "PLATE,1,1,W-006-1,2,1", "PLATE,1,1,W-006-1,2,-1"),
            (GUSSET, "W-009_weldment.csv", "CORNER 0.500", "CORNER 0.250"),
            (GUSSET, "W-009_weldment.csv", "UPPER", "LOWER"),
            (GUSSET, "W-009_W-009-2.dxf", "5.000000", "4.900000"),
        ]
        for spec, name, old, new in cases:
            with self.subTest(f"{old!r} -> {new!r}"):
                self.assertNotEqual(self.damage(name, old, new, spec), [])

    def test_missing_laser_file(self):
        (self.folder / "W-001_W-001-3.dxf").unlink()
        self.assertEqual(len(check.check(SPEC, self.folder)), 1)


if __name__ == "__main__":
    unittest.main()
