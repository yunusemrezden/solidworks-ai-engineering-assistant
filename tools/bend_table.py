"""Bend settings of one shop in one file, instead of numbers in the code.

    python tools/bend_table.py --material A36 --thickness 0.25 --radius 0.25
    python tools/bend_table.py --add --material A36 --thickness 0.25 --radius 0.25 \\
        --method air --die 2 --k 0.434 --bend-to 91.5 --source "three test strips"

settings/bend_table.csv holds one row for each material, thickness, inside
radius, method and die. The K-factor changes the flat length. Springback changes
the angle and is corrected by bending further (bend_to, for a 90 degree bend).
One must never be used to repair the other. No shop name belongs in the file.
Uses only the Python standard library.
"""
import argparse
import csv
import sys
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
TABLE = ROOT / "settings" / "bend_table.csv"
FIELDS = ["material", "thickness", "radius", "method", "die", "k_factor", "bend_to_for_90", "date", "source"]
METHODS = ("air", "bottomed", "formed")
OLD_DAYS = 365
TOL = 0.002


class TableError(Exception):
    pass


def check(row, line="new row"):
    try:
        t, r, die, k = (float(row[n]) for n in ("thickness", "radius", "die", "k_factor"))
        bend_to = float(row["bend_to_for_90"]) if row["bend_to_for_90"] else None
        date.fromisoformat(row["date"])
    except (ValueError, KeyError, TypeError) as error:
        raise TableError(f"{line}: {error}")
    if min(t, r) <= 0 or die < 0:
        raise TableError(f"{line}: thickness and radius must be larger than 0")
    if not 0.3 <= k <= 0.5:
        raise TableError(f"{line}: K-factor {k} is outside 0.3 to 0.5. Measure the test bend again")
    if bend_to is not None and not 90 <= bend_to <= 110:
        raise TableError(f"{line}: bend_to_for_90 must be 90 to 110")
    if row["method"] not in METHODS:
        raise TableError(f"{line}: method must be {', '.join(METHODS)}")
    if not row["source"].strip():
        raise TableError(f"{line}: a value without a source cannot be trusted")
    return row


def read(path=TABLE):
    if not Path(path).exists():
        return []
    with open(path, newline="", encoding="utf-8") as f:
        return [check(row, f"line {n}") for n, row in enumerate(csv.DictReader(f), 2)]


def find(rows, material, thickness, radius, method=None, die=None):
    """The matching row, or an explanation. Never the nearest one: that would be a guess."""
    hits = [r for r in rows if r["material"].upper() == material.upper()
            and abs(float(r["thickness"]) - thickness) < TOL and abs(float(r["radius"]) - radius) < TOL
            and (method is None or r["method"] == method) and (die is None or abs(float(r["die"]) - die) < TOL)]
    if not hits:
        raise TableError(f"no row for {material}, {thickness:g} thick, radius {radius:g}. Make a test bend, "
                         "or use an estimated K-factor and say so")
    if len({r["k_factor"] for r in hits}) > 1:
        kinds = ", ".join(f"{r['method']} with die {r['die']}" for r in hits)
        raise TableError(f"several rows match: {kinds}. Name the method and the die")
    return max(hits, key=lambda r: r["date"])


def warnings(row, today=None):
    age = ((today or date.today()) - date.fromisoformat(row["date"])).days
    return [f"this value is {age} days old. Tools wear: make a new test bend"] if age > OLD_DAYS else []


def add(row, path=TABLE):
    check(row)
    rows = read(path)
    same = ("material", "thickness", "radius", "method", "die", "date")
    if any(all(str(r[n]) == str(row[n]) for n in same) for r in rows):
        raise TableError("this row is already in the table for today")
    path = Path(path)
    path.parent.mkdir(exist_ok=True)
    new = not path.exists()
    with open(path, "a", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, FIELDS)
        if new:
            writer.writeheader()
        writer.writerow(row)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--material", required=True)
    parser.add_argument("--thickness", type=float, required=True)
    parser.add_argument("--radius", type=float, required=True)
    parser.add_argument("--method", choices=METHODS)
    parser.add_argument("--die", type=float, help="die opening")
    parser.add_argument("--add", action="store_true")
    parser.add_argument("--k", type=float)
    parser.add_argument("--bend-to", type=float)
    parser.add_argument("--source", default="")
    parser.add_argument("--table", type=Path, default=TABLE)
    a = parser.parse_args(argv)
    try:
        if a.add:
            add({"material": a.material, "thickness": a.thickness, "radius": a.radius, "method": a.method or "",
                 "die": 0 if a.die is None else a.die, "k_factor": a.k, "bend_to_for_90": a.bend_to or "",
                 "date": date.today().isoformat(), "source": a.source}, a.table)
            print("row added")
            return 0
        row = find(read(a.table), a.material, a.thickness, a.radius, a.method, a.die)
        print(f"K-factor {row['k_factor']}, {row['method']}, die {row['die']}, "
              f"90 degrees: bend to {row['bend_to_for_90'] or 'not measured'}")
        print(f"From: {row['source']}, {row['date']}")
        for w in warnings(row):
            print("WARNING:", w)
        return 0
    except (TableError, OSError) as error:
        print(f"STOPPED: {error}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
