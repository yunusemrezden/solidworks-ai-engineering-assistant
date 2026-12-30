"""Make the form of the other hand of a welded assembly.

    python tools/mirror.py specs/W-007.json W-008 --axis x

Writes specs/W-008.json: the mirror image across the plane x = 0 (or y, z).
Left and right hand become two forms, two part files and two drawings on
purpose. Two hands in one file share a cut list, and one of them ends up with
the wrong text. Nothing else changes: the sizes keep their status and source.
Uses only the Python standard library.
"""
import argparse
import copy
import json
import sys
from pathlib import Path

import weldment


def turn(text, axis):
    """'+x 5' -> '-x 5' if the direction is the mirrored one."""
    text = text.strip()
    way, space, size = text.partition(" ")
    sign, letter = (way[0], way[1:]) if way[0] in "+-" else ("+", way)
    if letter.lower() == axis:
        sign = "-" if sign == "+" else "+"
    return f"{sign}{letter}{space}{size}"


def neat(x):
    return round(x, 6) + 0.0


def mirror(spec, new_id, axis="x"):
    if axis not in ("x", "y", "z"):
        raise weldment.PlanError("axis must be x, y or z")
    out = copy.deepcopy(spec)
    out["part_id"] = new_id
    out["request"] = f"Mirror image of {spec['part_id']}. {spec.get('request', '')}"
    for name, entry in out.items():
        if name.startswith("plate_") and isinstance(entry, dict):
            if "legs" in entry:
                if entry["run"].strip("+-").lower() == axis:
                    entry[axis] = neat(-entry[axis] - entry["length"])
                else:
                    entry[axis] = neat(-entry[axis])
                    entry["legs"] = ", ".join(turn(t, axis) for t in entry["legs"].split(","))
                    entry["side"] = turn(entry["side"], axis)
            else:
                entry[axis] = neat(-entry[axis] - entry["d" + axis])
                if entry.get("clips"):
                    entry["clips"] = ", ".join(" ".join(w if n == 0 else turn(w, axis) for n, w in enumerate(t.split()))
                                               for t in entry["clips"].split(","))
        elif name.startswith("hole_") and isinstance(entry, dict) and axis in entry:
            entry[axis] = neat(-entry[axis])
    return out


def write(spec, path):
    """One entry on each line, like the other forms."""
    lines = [f"  {json.dumps(k)}: {json.dumps(v, ensure_ascii=False)}" for k, v in spec.items()]
    path.write_text("{\n" + ",\n".join(lines) + "\n}\n", encoding="utf-8")


def main():
    ask = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ask.add_argument("form")
    ask.add_argument("new_id")
    ask.add_argument("--axis", default="x")
    a = ask.parse_args()
    source = Path(a.form)
    target = source.with_name(a.new_id + ".json")
    if target.exists():
        print(f"STOPPED: {target} exists already")
        return 1
    try:
        other = mirror(json.loads(source.read_text(encoding="utf-8")), a.new_id, a.axis)
        result = weldment.plan(other)
    except (weldment.PlanError, KeyError, TypeError, ValueError) as error:
        print(f"STOPPED: {error}")
        return 1
    write(other, target)
    print(f"Written: {target}")
    weldment.show(result)
    return 0


if __name__ == "__main__":
    sys.exit(main())
