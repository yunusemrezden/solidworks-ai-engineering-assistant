"""Independent check of a welded assembly: compare the form with what CAD made.

    python tools/verify_weldment.py specs/W-001.json output/<run folder>

Reads <part_id>_weldment.csv (measured bodies, holes, cut list and the finished
drawing) and every laser file. The wanted values come from tools/weldment.py,
which reads only the form.
"""
import csv
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import weldment

TOL = 0.0011            # the macro writes four decimals
TEXT_GAP = 0.3          # etched text: distance to lines, holes and edges
SEEN = {(2, 1): ("*Front", lambda x, y, z: (x, y)), (2, -1): ("*Back", lambda x, y, z: (-x, y)),
        (1, 1): ("*Top", lambda x, y, z: (x, -z)), (1, -1): ("*Bottom", lambda x, y, z: (x, z)),
        (0, 1): ("*Right", lambda x, y, z: (-z, y)), (0, -1): ("*Left", lambda x, y, z: (z, y))}


def near(a, b, tol=TOL):
    return len(a) == len(b) and all(abs(x - y) <= tol for x, y in zip(a, b))


def same_set(got, want, tol=TOL):
    """Every wanted entry exactly once, and nothing else."""
    left = list(got)
    missing = []
    for w in want:
        hit = next((g for g in left if near(g, w, tol)), None)
        if hit is None:
            missing.append(w)
        else:
            left.remove(hit)
    return missing, left


def ordered(line):
    a, b = tuple(line[:2]), tuple(line[2:])
    return (*a, *b) if a <= b else (*b, *a)


def view_of(p, point_uv):
    """Plate directions -> right and up on the paper."""
    xyz = [0.0, 0.0, 0.0]
    xyz[p.u], xyz[p.v] = point_uv
    return SEEN[p.axis, p.etch_side or 1][1](*xyz)


def read_run(path):
    run = {"plates": {}, "holes": [], "bends": [], "fixed": {}, "folded": {}, "bom": [], "views": [], "exploded": False, "end": None}
    view = None
    for row in csv.reader(path.read_text(encoding="cp1252").splitlines()):
        kind, data = row[0], row[1:]
        if kind == "PLATE":
            run["plates"][int(data[0])] = {"item": int(data[1]), "name": data[2], "axis": int(data[3]),
                                           "side": int(data[4]), "box": [float(x) for x in data[5:11]],
                                           "volume": float(data[11])}
        elif kind == "FIXED":
            run["fixed"][int(data[0])] = int(data[1])
        elif kind == "FOLDED":
            run["folded"][int(data[0])] = [float(x) for x in data[1:7]]
        elif kind == "BEND":
            run["bends"].append((int(data[0]), *map(float, data[1:])))
        elif kind == "HOLE":
            run["holes"].append((int(data[0]), *map(float, data[1:])))
        elif kind == "BOM":
            run["bom"].append(tuple(data))
        elif kind == "VIEW":
            view = {"sheet": data[0], "name": data[1], "look": data[2], "pos": (float(data[3]), float(data[4])),
                    "scale": float(data[5]), "bodies": 0, "lines": [], "notes": [], "dims": [], "origin": (0, 0)}
            run["views"].append(view)
        elif kind == "LINE":
            view["lines"].append((data[0], *map(float, data[1:5])))
        elif kind == "SHOWN":
            view["bodies"] = int(data[0])
        elif kind == "ORIGIN":
            view["origin"] = (float(data[0]), float(data[1]))
        elif kind == "NOTE":
            view["notes"].append((data[0], float(data[1]), float(data[2]), data[3]))
        elif kind == "DIM":
            view["dims"].append((float(data[0]), data[1]))
        elif kind == "EXPLODED":
            run["exploded"] = True
        elif kind == "END":
            run["end"] = data
    return run


def read_dxf(path):
    """Entities of a simple DXF file as (type, layer, numbers, text)."""
    raw = path.read_text().splitlines()
    pairs = [(raw[i].strip(), raw[i + 1].strip()) for i in range(0, len(raw) - 1, 2)]
    colors, entities, now = {}, [], None
    for code, value in pairs:
        if code == "0":
            now = {"type": value}
            entities.append(now)
        elif now is not None:
            now.setdefault(code, value)
    for e in entities:
        if e["type"] == "LAYER":
            colors[e["2"]] = e["62"]
    return colors, [e for e in entities if e["type"] in ("LINE", "CIRCLE", "TEXT")]


def segment_gap(x, y, line):
    x1, y1, x2, y2 = line
    t = ((x - x1) * (x2 - x1) + (y - y1) * (y2 - y1)) / ((x2 - x1) ** 2 + (y2 - y1) ** 2)
    t = min(1, max(0, t))
    return ((x - x1 - t * (x2 - x1)) ** 2 + (y - y1 - t * (y2 - y1)) ** 2) ** .5


def text_room(name, x, y, high, lines, holes):
    """Smallest distance along the whole length of a centred text."""
    half = 0.375 * high * len(name)
    points = [x + half * k / 8 for k in range(-8, 9)]
    # The text must not cross a line, so its ends are compared as well
    return min(min([segment_gap(q, y, s) for s in lines] + [((q - a) ** 2 + (y - b) ** 2) ** .5 - r for a, b, r in holes])
               for q in points)


def check(spec, folder):
    errors = []
    run = read_run(Path(folder) / f"{spec['part_id']}_weldment.csv")
    want = weldment.plan(spec, run["fixed"])
    plates = want["plates"]
    if not run["end"] or run["end"][0] != "True":
        return [f"the run did not finish: {run['end']}"]

    # ---- bodies and holes
    for p in plates:
        got = run["plates"].get(p.number)
        if got is None:
            errors.append(f"plate {p.number} was not measured")
            continue
        if not near(got["box"], p.lo + p.hi):
            errors.append(f"plate {p.number}: box {got['box']}, wanted {p.lo + p.hi}")
        if (got["axis"], got["side"]) != (p.axis, p.etch_side):
            errors.append(f"plate {p.number}: etched face {got['axis'], got['side']}, wanted {p.axis, p.etch_side}")
        if (got["item"], got["name"]) != (p.item, p.name):
            errors.append(f"plate {p.number}: {got['item'], got['name']}, wanted {p.item, p.name}")
        volume = weldment.weight(p, want["material"]) / weldment.DENSITY[want["material"]]
        if abs(got["volume"] - volume) > 0.002:
            errors.append(f"plate {p.number}: volume {got['volume']}, wanted {volume:.4f}")
        # Holes on the folded piece: every leg is thin in its own direction
        holes, legs = [h[1:] for h in run["holes"] if h[0] == p.number], []
        for g in p.legs:
            for u, v, d in g.holes:
                at = {g.u: u, g.v: v}
                legs.append((g.axis, at, d))
        for axis, at, d in legs:
            hit = next((h for h in holes if int(h[4]) == axis and abs(h[3] - d) <= TOL
                        and all(abs(h[k] - at[k]) <= TOL for k in at)), None)
            if hit is None:
                errors.append(f"plate {p.number}: no hole {d} at {at}")
            else:
                holes.remove(hit)
        if holes:
            errors.append(f"plate {p.number}: extra holes {holes}")
        if p.bent:
            errors += check_folded(p, run)

    # ---- parts list on the drawing
    rows = [(str(r["item"]), r["name"], r["description"], str(r["qty"])) for r in want["parts_list"]]
    if run["bom"] != rows:
        errors.append(f"parts list {run['bom']}, wanted {rows}")
    balloons = sorted(n[3] for v in run["views"] for n in v["notes"] if n[3].startswith("BALLOON"))
    if balloons != sorted(f"BALLOON {r[0]}" for r in rows):
        errors.append(f"balloons {balloons}")

    if any(p.etch_side for p in plates) and not run["exploded"]:
        errors.append("the assembly is not shown exploded")

    # ---- every piece: view, etched lines, texts, box, sizes
    sheets = [v for v in run["views"] if v["sheet"].startswith("PLATES")]
    pieces = [v for v in sheets if v["name"].startswith("PIECE ")]
    if any(v["bodies"] != 1 for v in sheets):
        errors.append("a view shows more than its own piece")
    if len(pieces) != len(want["boxes"]):
        errors.append(f"{len(pieces)} piece views, wanted {len(want['boxes'])}")
    for box in want["boxes"]:
        p = plates[box["plate"] - 1]
        view = next((v for v in pieces if v["name"] == f"PIECE {box['name']}"), None)
        # The box hangs on the side view of the finished piece
        side = [v for v in sheets if v["name"] == f"{'FOLDED' if p.bent else 'EDGE'} {box['name']}"]
        holder = side[0] if side else None
        notes = [n[3] for n in holder["notes"] if box["text"][0] in n[3].split("/")] if holder else []
        if view is None or len(notes) != 1:
            errors.append(f"{box['name']}: no view or no information box")
            continue
        errors += [f"{box['name']}: {e}" for e in check_piece(p, box, view, notes[0], want["etch_name"])]
        errors += [f"{box['name']}: {e}" for e in check_side_view(p, side)]
        errors += [f"{box['name']} laser file: {e}" for e in
                   check_dxf(p, Path(folder) / f"{spec['part_id']}_{box['name']}.dxf", want["etch_name"])]
    return errors


def check_folded(p, run):
    """Outside size and bend cylinders of the piece as it was built."""
    errors = []
    lo, hi = folded_box(p)
    if not near(run["folded"].get(p.number, []), lo + hi):
        errors.append(f"plate {p.number}: folded box {run['folded'].get(p.number)}, wanted {lo + hi}")
    a, b = [k for k in range(3) if k != p.run]
    want = [(x.centre[a], x.centre[b], q) for x in p.bends for q in (p.radius, p.radius + p.thickness)]
    got = [(n[1 + a], n[1 + b], n[4]) for n in run["bends"] if n[0] == p.number]
    missing, extra = same_set(got, want)
    if missing or extra:
        errors.append(f"plate {p.number}: bends missing {missing}, extra {extra}")
    return errors


def folded_box(p):
    boxes = [(g.lo, g.hi) for g in p.legs]
    boxes += [(q.lo, q.hi) for q in (weldment.BendBox(p, b) for b in p.bends)]
    return [min(q[0][k] for q in boxes) for k in range(3)], [max(q[1][k] for q in boxes) for k in range(3)]


def check_side_view(p, views):
    """The finished piece seen along its length, with its two outside sizes.

    For a flat plate these are the thickness and the shorter side."""
    if len(views) != 1:
        return [f"{len(views)} side views, wanted 1"]
    errors, view = [], views[0]
    lo, hi = folded_box(p) if p.bent else (p.lo, p.hi)
    run = p.run if p.bent else p.v if hi[p.v] - lo[p.v] > hi[p.u] - lo[p.u] + TOL else p.u
    if view["look"] != SEEN[run, 1][0]:
        errors.append(f"side view from {view['look']}, wanted {SEEN[run, 1][0]}")
    if any(d[1] == "True" for d in view["dims"]):
        errors.append("a dimension of the side view lost its edge")
    want = sorted(hi[k] - lo[k] for k in range(3) if k != run)
    if not near(sorted(d[0] for d in view["dims"]), want):
        errors.append(f"side view sizes {view['dims']}, wanted {want}")
    return errors


def check_piece(p, box, view, note, etch_name):
    errors = []
    look, turn = SEEN[p.axis, p.etch_side or 1]
    if view["look"] != look:
        errors.append(f"seen from {view['look']}, wanted {look}")
    joined = note       # PROFILE holds a slash itself, so compare the whole text
    for line in box["text"]:
        if line not in joined:
            errors.append(f"box does not say {line!r}: {joined}")

    # Sketch lines are relative to the view position, in full size
    lines = [n for n in view["lines"]]
    if any(n[0] not in ("ETCH", "BEND") for n in lines):
        errors.append("a sketch line is not on the ETCH or BEND layer")
    scale, (ox, oy), (px, py) = view["scale"], view["origin"], view["pos"]
    for layer, wanted in (("ETCH", p.etch), ("BEND", p.bend_lines())):
        got = [ordered((a + (px - ox) / scale, b + (py - oy) / scale, c + (px - ox) / scale, d + (py - oy) / scale))
               for name, a, b, c, d in lines if name == layer]
        missing, extra = same_set(got, [ordered((*view_of(p, a), *view_of(p, b))) for a, b in wanted], 0.003)
        if missing or extra:
            errors.append(f"{layer} lines missing {missing}, extra {extra}")

    texts = [n[3] for n in view["notes"] if n[0] == "ETCH"]
    wanted = [m[0] for m in p.marks] + ([p.name] if etch_name else [])
    if sorted(texts) != sorted(wanted):
        errors.append(f"etched texts {texts}, wanted {wanted}")
    corners = [view_of(p, (p.lo[p.u], p.lo[p.v])), view_of(p, (p.hi[p.u], p.hi[p.v]))]
    wide, high = (abs(corners[0][k] - corners[1][k]) for k in (0, 1))
    if any(d[1] == "True" for d in view["dims"]):
        errors.append("a dimension lost its edge")
    if not near(sorted(d[0] for d in view["dims"]), sorted((wide, high))):
        errors.append(f"dimensions {view['dims']}, wanted {wide:g} and {high:g}")
    left, low = min(c[0] for c in corners), min(c[1] for c in corners)
    for u, v, d in p.holes:
        a, b = view_of(p, (u, v))
        if f"{d:.3f}  X {a - left:.3f}  Y {b - low:.3f}" not in joined:
            errors.append(f"hole {d:.3f} at {a - left:.3f}, {b - low:.3f} is not in the box")
    for (hu, hv), c in p.clips.items():
        a, b = view_of(p, (p.hi[p.u] if hu else p.lo[p.u], p.hi[p.v] if hv else p.lo[p.v]))
        text = f"CUT {'LOWER' if abs(b - low) < TOL else 'UPPER'} {'LEFT' if abs(a - left) < TOL else 'RIGHT'} CORNER {c:.3f} x 45\u00b0"
        if text not in joined:
            errors.append(f"box does not say {text!r}")
    for n, (bend, line) in enumerate(zip(p.bends, p.bend_lines()), 1):
        (x1, y1), (x2, y2) = (view_of(p, q) for q in line)
        place = f"X {x1 - left:.3f}" if abs(x1 - x2) < TOL else f"Y {y1 - low:.3f}"
        text = f"BEND {n}: {place}  {'UP' if p.bend_is_up(bend) else 'DOWN'} 90\u00b0  R {p.radius:.3f}"
        if text not in joined:
            errors.append(f"box does not say {text!r}")
    if p.bent and f"K {p.k_factor:.3f}" not in joined:
        errors.append("the K-factor is not in the box")
    return errors


def check_dxf(p, path, etch_name):
    if not path.exists():
        return ["missing"]
    errors = []
    colors, entities = read_dxf(path)
    if colors.get("ETCH") != "2" or colors.get("CUT") == "2":
        errors.append(f"colors {colors}")
    c1, c2 = view_of(p, (p.lo[p.u], p.lo[p.v])), view_of(p, (p.hi[p.u], p.hi[p.v]))
    x1, x2, y1, y2 = *sorted((c1[0], c2[0])), *sorted((c1[1], c2[1]))
    corners = [view_of(p, q) for q in p.outline()]
    outline = [ordered((*a, *b)) for a, b in zip(corners, corners[1:] + corners[:1])]
    wanted = {"CUT": outline, "ETCH": [ordered((*view_of(p, a), *view_of(p, b))) for a, b in p.etch]}
    for layer, want in wanted.items():
        got = [ordered([float(e[k]) for k in ("10", "20", "11", "21")])
               for e in entities if e["type"] == "LINE" and e["8"] == layer]
        missing, extra = same_set(got, want)
        if missing or extra:
            errors.append(f"{layer} lines missing {missing}, extra {extra}")
    if any(e["8"] not in wanted for e in entities):
        errors.append("something is on another layer")
    circles = [tuple(float(e[k]) for k in ("10", "20", "40")) for e in entities if e["type"] == "CIRCLE"]
    holes = [(*view_of(p, (u, v)), d / 2) for u, v, d in p.holes]
    missing, extra = same_set(circles, holes)
    if missing or extra or any(e["8"] != "CUT" for e in entities if e["type"] == "CIRCLE"):
        errors.append(f"holes missing {missing}, extra {extra}")

    texts = [(e["1"], float(e["11"]), float(e["21"]), e["8"], float(e["40"])) for e in entities if e["type"] == "TEXT"]
    want_text = [(m[0], *view_of(p, m[1:])) for m in p.marks]
    for name, x, y in want_text:
        if not any(t[0] == name and near(t[1:3], (x, y)) for t in texts):
            errors.append(f"mark {name} is not at {x:g}, {y:g}")
    if sorted(t[0] for t in texts) != sorted([m[0] for m in p.marks] + ([p.name] if etch_name else [])):
        errors.append(f"texts {[t[0] for t in texts]}")
    for name, x, y, layer, high in texts:
        if layer != "ETCH":
            errors.append(f"text {name} would be cut")
        bends = [ordered((*view_of(p, a), *view_of(p, b))) for a, b in p.bend_lines()]
        gaps = [segment_gap(x, y, q) for q in outline + wanted["ETCH"] + bends]
        gaps += [((x - a) ** 2 + (y - b) ** 2) ** .5 - r for a, b, r in holes]
        if min(gaps) < TEXT_GAP or not (x1 < x < x2 and y1 < y < y2):
            errors.append(f"text {name} is too close to a line, a hole or an edge")
        elif name == p.name and text_room(name, x, y, high, outline + wanted["ETCH"] + bends, holes) < 0.1:
            errors.append(f"text {name} runs over a line, a hole or an edge")
    return errors


def main(spec_path, folder):
    spec = json.loads(Path(spec_path).read_text(encoding="utf-8"))
    try:
        errors = check(spec, folder)
    except (weldment.PlanError, OSError) as error:
        errors = [str(error)]
    for e in errors:
        print("  " + e)
    print(f"{spec['part_id']}: {'OK' if not errors else str(len(errors)) + ' MISMATCHES'}")
    return 1 if errors else 0


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    sys.exit(main(sys.argv[1], sys.argv[2]))
