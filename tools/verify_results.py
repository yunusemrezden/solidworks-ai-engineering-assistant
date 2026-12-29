"""Independent check of a run: python verify_results.py <specs folder> <results.csv>

Recalculates every expected size from the original spec files, without using
any number the macro calculated, and compares it with what CAD measured.
"""
import cmath
import csv
import json
import math
import sys
from pathlib import Path

TOL_IN = 0.0001
TOL_DEG = 0.01


def expected(spec):
    v = {k: x["value"] for k, x in spec.items() if isinstance(x, dict)}
    t, r, k = v["thickness"], v["inside_radius"], v["k_factor"]
    allowance = math.radians(v["bend_angle"]) * (r + k * t)
    deduction = 2 * (r + t) - allowance  # valid for 90 degree bends
    return {
        "folded_x": v["base_length"],
        "folded_y": v["base_width"],
        "folded_z": v["flange_length"] + t,
        "flat_x": v["base_length"],
        "flat_y": v["base_width"] + v["flange_length"] + t - deduction,
        "flat_z": t,
        "measured_thickness": t,
        "measured_radius": r,
        "measured_k": k,
        "measured_angle": v["bend_angle"],
    }


# ASME B18.2.8 minimum clearance hole, ASME B18.3 sharp head diameter
HOLES = {
    ("#10", "close"): 0.206, ("#10", "normal"): 0.221, ("#10", "loose"): 0.238,
    ("1/4", "close"): 0.266, ("1/4", "normal"): 0.281, ("1/4", "loose"): 0.297,
    ("5/16", "close"): 0.328, ("5/16", "normal"): 0.344, ("5/16", "loose"): 0.359,
}
HEADS = {"#10": 0.411, "1/4": 0.531, "5/16": 0.656}


def expected_bent(spec):
    t, r, k, w = (spec[n]["value"] for n in ("thickness", "inside_radius", "k_factor", "width"))
    legs = [float(x) for x in spec["legs"]["value"].split(",")]
    bends = [float(x) for x in spec["bends"]["value"].split(",")]

    # Flat length: neutral line. A left bend has side A on its outside.
    setback = [(r + t if b > 0 else r) * math.tan(math.radians(abs(b)) / 2) for b in bends]
    flat = sum(legs)
    for b, s in zip(bends, setback):
        flat += math.radians(abs(b)) * (r + k * t) - 2 * s

    # Envelope: walk the profile, add the thickness on the left and
    # follow the outside of every bend in small steps
    pos, step, pts = 0j, 1 + 0j, []
    for n, leg in enumerate(legs):
        end = pos + leg * step
        before = 0 if n == 0 else setback[n - 1]
        after = 0 if n == len(bends) else setback[n]
        for q in (pos + before * step, end - after * step):
            pts += [q, q + t * step * 1j]
        pos = end
        if n < len(bends):
            side = 1j if bends[n] > 0 else -1j
            tangent = pos - after * step
            centre = tangent + side * step * (r + t if bends[n] > 0 else r)
            for i in range(2001):
                turned = step * cmath.exp(1j * math.radians(bends[n] * i / 2000))
                pts.append(centre - side * turned * (r + t))
            step = turned

    want = {
        "thickness": t, "inside_radius": r, "k_factor": k, "folded_width": w,
        "folded_x": max(q.real for q in pts) - min(q.real for q in pts),
        "folded_y": max(q.imag for q in pts) - min(q.imag for q in pts),
    }
    want.update(zip(("flat_small", "flat_middle", "flat_large"), sorted((t, w, flat))))
    for n in range(1, spec["hole_count"] + 1):
        h = spec[f"hole_{n}"]
        if h["head"] == "slot":
            want[f"hole_{n}_slot_width"] = HOLES[h["screw"], h["fit"]]
            want[f"hole_{n}_slot_length"] = h["length"]
        else:
            want[f"hole_{n}_diameter"] = HOLES[h["screw"], h["fit"]]
        want[f"hole_{n}_along"] = h["along"]
        want[f"hole_{n}_across"] = h["across"]
        if h["head"] == "countersunk":
            want[f"hole_{n}_sink_diameter"] = HEADS[h["screw"]]
            want[f"hole_{n}_sink_angle"] = h["angle"]

    # Dimensions that SOLIDWORKS measured on the drawing
    for n, leg in enumerate(legs, 1):
        want[f"leg_{n}_length"] = leg
        # Legs next to a slanted bend carry a note, not a dimension
        if all(abs(b) == 90 for b in bends[max(n - 2, 0):n]):
            want[f"drawing_leg_{n}"] = leg
    for n, b in enumerate(bends, 1):
        want[f"bend_{n}_angle"] = b
        if abs(b) != 90:
            want[f"drawing_angle_{n}"] = 180 - abs(b)
    want["drawing_width"] = want["drawing_flat_width"] = w
    want["drawing_flat_length"] = flat
    want["volume"], want["cut_length"] = volume_and_cut(spec, flat)
    return want


# Etched marks on UP bends: length, and distance from the side edge
ETCH_LENGTH = ETCH_MARGIN = 0.375


def bend_lines(spec):
    """Distance of every bend line from the start of the flat sheet."""
    t, r, k = (spec[n]["value"] for n in ("thickness", "inside_radius", "k_factor"))
    legs = [float(x) for x in spec["legs"]["value"].split(",")]
    bends = [float(x) for x in spec["bends"]["value"].split(",")]
    places, end = [], 0.0
    for leg, b in zip(legs, bends):
        setback = (r + t if b > 0 else r) * math.tan(math.radians(abs(b)) / 2)
        allowance = math.radians(abs(b)) * (r + k * t)
        places.append(end + leg - setback + allowance / 2)
        end += leg - 2 * setback + allowance
    return places


def check_etch(spec, lines, rounds, name):
    """Holes seen from the etched face, marks on UP bends, no bend line left to cut."""
    width = spec["width"]["value"]
    if width > 2 * (ETCH_MARGIN + ETCH_LENGTH):
        starts = [ETCH_MARGIN, width - ETCH_MARGIN - ETCH_LENGTH]
    else:
        starts = [(width - ETCH_LENGTH) / 2]
    bends = [float(x) for x in spec["bends"]["value"].split(",")]
    flipped = sum(1 if b > 0 else -1 for b in bends) < 0
    places = bend_lines(spec)
    xs = [x for s in lines for x in (s[2], s[4])]
    ys = [y for s in lines for y in (s[3], s[5])]
    along_y = abs(max(ys) - min(ys) - width) > TOL_IN

    def fits(turned):
        def sheet(x, y):
            """Drawing point to (along, across), as a pure rotation of the sheet."""
            x, y = x - min(xs), y - min(ys)
            if along_y:
                x, y = y, max(xs) - min(xs) - x
            length = (max(ys) - min(ys)) if along_y else (max(xs) - min(xs))
            if turned:
                x, y = length - x, width - y
            # From the B side, across runs down the sheet
            return x, y if flipped else width - y

        near = lambda a, b: all(abs(p - q) < TOL_IN for p, q in zip(a, b))
        marks, cuts = [], []
        for layer, colour, x1, y1, x2, y2 in lines:
            ends = sorted([sheet(x1, y1), sheet(x2, y2)], key=lambda q: q[::-1])
            (marks if layer == "ETCH" and colour == "2" else cuts).append(ends)
        want = [[(p, s), (p, s + ETCH_LENGTH)] for p, b in zip(places, bends)
                if (b > 0) != flipped for s in starts]
        if len(want) != len(marks) or not all(
                any(near(w[0], m[0]) and near(w[1], m[1]) for m in marks) for w in want):
            return "etched marks are missing or misplaced"
        if any(near((a[0], b[0]), (p, p)) for a, b in cuts for p in places if b[1] - a[1] > width / 2):
            return "a bend line is still on the cut layer"

        centres = [(kind, sheet(x, y)) for kind, x, y, _ in rounds]
        for n in range(1, spec["hole_count"] + 1):
            h = spec[f"hole_{n}"]
            i = h["leg"] - 1
            along = h["along"] if i == 0 else places[i - 1] + h["along"] - corner(spec, i - 1)
            points, kind = [(along, h["across"])], "CIRCLE"
            if h["head"] == "slot":
                d, kind = (h["length"] - HOLES[h["screw"], h["fit"]]) / 2, "ARC"
                dx, dy = (0, d) if h["direction"] == "across" else (d, 0)
                points = [(along - dx, h["across"] - dy), (along + dx, h["across"] + dy)]
            if not all(any(k == kind and near(q, c) for k, c in centres) for q in points):
                return f"hole {n} is mirrored or misplaced"
        return ""

    problems = [fits(False), fits(True)]
    if "" in problems:
        return 0
    print(f"{name}: DXF, {problems[0]}")
    return 1


def corner(spec, i):
    """From the bend line to the sharp corner, along the next leg."""
    t, r, k = (spec[n]["value"] for n in ("thickness", "inside_radius", "k_factor"))
    b = float(spec["bends"]["value"].split(",")[i])
    setback = (r + t if b > 0 else r) * math.tan(math.radians(abs(b)) / 2)
    return setback - math.radians(abs(b)) * (r + k * t) / 2


# Density lb/in3, air bend radius as a part of the die opening, tonnage factor
MATERIALS = {"A36": (0.284, 0.16, 1.0), "304": (0.289, 0.21, 1.4), "5052-H32": (0.097, 0.12, 0.55)}
# Springback of a 90 degree bend at radius = thickness: formula factor, upper table value
SPRINGBACK = {"A36": (1.0, 1.0), "304": (3.5, 3.0), "5052-H32": (3.0, 2.0)}
DIES = (0.25, 0.3125, 0.375, 0.5, 0.625, 0.75, 1, 1.25, 1.5, 2, 2.5, 3, 4, 5, 6)


def volume_and_cut(spec, flat):
    """Volume of the bent part and length of all cuts in the flat sheet."""
    t, r, k, w = (spec[n]["value"] for n in ("thickness", "inside_radius", "k_factor", "width"))
    bends = [abs(math.radians(float(x))) for x in spec["bends"]["value"].split(",")]
    # The flat sheet has the length of the neutral line, the volume that of the middle line
    volume = t * w * (flat + sum(b * (t / 2 - k * t) for b in bends))
    cut = 2 * (flat + w)
    for n in range(1, spec["hole_count"] + 1):
        h = spec[f"hole_{n}"]
        d = HOLES[h["screw"], h["fit"]]
        extra = h["length"] - d if h["head"] == "slot" else 0
        volume -= t * (math.pi * d * d / 4 + d * extra)
        cut += math.pi * d + 2 * extra
        if h["head"] == "countersunk":
            big, tan = HEADS[h["screw"]], math.tan(math.radians(h["angle"]) / 2)
            # Cone up to its tip, minus the small tip, minus the hole already counted
            volume -= math.pi / 24 * (big ** 3 - d ** 3) / tan - math.pi * d * d / 4 * (big - d) / 2 / tan
    return volume, cut


def check_bending(spec, rows, name):
    """Weight, die, radius, tons and leg lengths, compared with the macro."""
    material = spec.get("material", {}).get("value", "").upper()
    if not material:
        return 0 if not rows else 1
    density, part, factor = MATERIALS[material]
    t, r, w = (spec[n]["value"] for n in ("thickness", "inside_radius", "width"))
    legs = [float(x) for x in spec["legs"]["value"].split(",")]
    bends = [float(x) for x in spec["bends"]["value"].split(",")]
    tans = [math.tan(math.radians(abs(b)) / 2) for b in bends]
    gaps = [0] + [(r + t if b > 0 else r) * q for b, q in zip(bends, tans)] + [0]
    die = min((d for d in DIES if d >= 6 * t - 1e-9), key=lambda d: (round(abs(d - r / part), 9), d))
    flat = expected_bent(spec)["drawing_flat_length"]
    warnings = int(abs(part * die - r) > r / 4)
    places, want = bend_lines(spec), []
    for i, (b, q) in enumerate(zip(bends, tans)):
        needed = die / 2 / math.cos(math.radians(abs(b)) / 2)
        free = min(legs[i] - gaps[i], legs[i + 1] - gaps[i + 2]) + (t * q if b < 0 else 0)
        warnings += (free < needed - 1e-6) + (abs(b) > 90)
        for n in range(1, spec["hole_count"] + 1):
            h = spec[f"hole_{n}"]
            j = h["leg"] - 1
            along = h["along"] if j == 0 else places[j - 1] + h["along"] - corner(spec, j - 1)
            reach = HOLES[h["screw"], h["fit"]] / 2
            if h["head"] == "countersunk":
                reach = HEADS[h["screw"]] / 2
            elif h["head"] == "slot" and h["direction"] == "along":
                reach = h["length"] / 2
            warnings += abs(along - places[i]) - reach < die / 2 - 1e-6
        want.append([i + 1, density * volume_and_cut(spec, flat)[0], die, part * die,
                     575 * t * t / die * w / 12 * factor, needed, free,
                     SPRINGBACK[material][0] / 2.1 * part * die / t * abs(b) / 90,
                     SPRINGBACK[material][1] * part * die / t * abs(b) / 90])
    want = [row + [warnings] for row in want]
    if len(want) != len(rows) or any(abs(a - b) > TOL_IN for x, y in zip(want, rows) for a, b in zip(x, y)):
        print(f"{name}: press brake estimate differs, expected {want}, got {rows}")
        return 1
    return 0


def read_dxf(path):
    """Return the size of the drawing in inch, all circles and arcs, and all lines."""
    lines = path.read_text(errors="replace").splitlines()
    pairs = [(lines[i].strip(), lines[i + 1].strip()) for i in range(0, len(lines) - 1, 2)]
    scale, items, inside = 1.0, [], False
    for i, (code, value) in enumerate(pairs):
        if value == "$INSUNITS":
            scale = {"1": 1.0, "4": 1 / 25.4, "5": 1 / 2.54, "6": 1 / 0.0254}.get(pairs[i + 1][1], 1.0)
        if code == "2" and pairs[i - 1] == ("0", "SECTION"):
            inside = value == "ENTITIES"
        if inside and code == "0":
            items.append((value, []))
        elif inside and items:
            items[-1][1].append((code, value))
    xs, ys, rounds, segments, arcs = [], [], [], [], []
    for kind, data in items:
        num = lambda c: [float(v) * scale for k, v in data if k == c]
        if kind == "LINE":
            xs += num("10") + num("11")
            ys += num("20") + num("21")
            named = dict(data)
            segments.append((named["8"], named.get("62"), *num("10"), *num("20"), *num("11"), *num("21")))
        elif kind in ("LWPOLYLINE", "VERTEX"):
            xs += num("10")
            ys += num("20")
        elif kind in ("CIRCLE", "ARC"):
            rounds.append((kind, num("10")[0], num("20")[0], num("40")[0]))
            turn = {c: float(v) for c, v in data if c in ("50", "51")}
            sweep = (turn.get("51", 360) - turn.get("50", 0)) % 360 or 360
            arcs.append((kind, math.radians(sweep) * num("40")[0]))
    return max(xs) - min(xs), max(ys) - min(ys), rounds, segments, arcs


def check_dxf(spec, path, name):
    if not path.exists():
        print(f"{name}: flat DXF missing")
        return 1
    want = expected_bent(spec)
    size_x, size_y, rounds, segments, arcs = read_dxf(path)
    bad = check_etch(spec, segments, rounds, name)
    pair = sorted((size_x, size_y))
    for got, target in zip(pair, sorted((want["drawing_flat_width"], want["drawing_flat_length"]))):
        if abs(got - target) > TOL_IN:
            bad += 1
            print(f"{name}: DXF size expected {target:.5f}, got {got:.5f}")
    cut = sum(math.dist(s[2:4], s[4:6]) for s in segments if s[0] != "ETCH")
    cut += sum(length for *_, length in arcs)
    if abs(cut - want["cut_length"]) > 0.001:
        bad += 1
        print(f"{name}: DXF cut length expected {want['cut_length']:.4f}, got {cut:.4f}")
    for n in range(1, spec["hole_count"] + 1):
        h = spec[f"hole_{n}"]
        radius = HOLES[h["screw"], h["fit"]] / 2
        kind = "ARC" if h["head"] == "slot" else "CIRCLE"
        same = sum(1 for k, _, _, r in rounds if k == kind and abs(r - radius) < TOL_IN)
        needed = sum((2 if o["head"] == "slot" else 1) for o in
                     (spec[f"hole_{m}"] for m in range(1, spec["hole_count"] + 1))
                     if (o["screw"], o["fit"], o["head"] == "slot") == (h["screw"], h["fit"], h["head"] == "slot"))
        if same < needed:
            bad += 1
            print(f"{name}: DXF is missing the outline of hole {n}")
    return bad


def check_bent(spec, measured, name):
    bad = 0
    want = expected_bent(spec)
    for key in sorted(want.keys() | measured.keys()):
        if key not in want or key not in measured:
            bad += 1
            print(f"{name}: {key} missing from the {'spec' if key not in want else 'model'}")
            continue
        tol = TOL_DEG if "angle" in key else TOL_IN
        if abs(want[key] - measured[key]) > tol:
            bad += 1
            print(f"{name}: {key} expected {want[key]:.5f}, got {measured[key]:.5f}")
    return bad


def main(spec_dir, results):
    bad = 0
    bent = {}
    checks = Path(results).with_name("checks.csv")
    if checks.exists():
        for spec, key, _, value, _ in csv.reader(checks.read_text().splitlines()):
            bent.setdefault(spec, {})[key] = float(value)
    bending = {}
    estimate = Path(results).with_name("bending.csv")
    if estimate.exists():
        for spec, *values in csv.reader(estimate.read_text().splitlines()):
            bending.setdefault(spec, []).append([float(v) for v in values])
    with open(results, newline="") as f:
        for row in csv.DictReader(f):
            if row["outcome"] != "PASS":
                print(f'{row["spec"]}: {row["outcome"]} ({row["detail"]})')
                continue
            spec = json.loads(Path(spec_dir, row["spec"]).read_text())
            if spec["part_type"] == "bent_bracket":
                bad += check_bent(spec, bent.get(row["spec"], {}), row["spec"])
                bad += check_dxf(spec, Path(results).with_name(row["part_id"] + "_flat.dxf"), row["spec"])
                bad += check_bending(spec, bending.get(row["spec"], []), row["spec"])
                print(f'{row["spec"]}: checked')
                continue
            for name, want in expected(spec).items():
                tol = TOL_DEG if name == "measured_angle" else TOL_IN
                got = float(row[name])
                if abs(got - want) > tol:
                    bad += 1
                    print(f'{row["spec"]}: {name} expected {want:.5f}, got {got:.5f}')
            print(f'{row["spec"]}: checked')
    print("MISMATCHES:", bad)
    return 1 if bad else 0


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    sys.exit(main(sys.argv[1], sys.argv[2]))
