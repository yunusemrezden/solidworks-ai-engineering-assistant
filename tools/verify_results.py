"""Independent check of a run: python verify_results.py <specs folder> <results.csv>

Recalculates every expected size from the original spec files, without using
any number the macro calculated, and compares it with what CAD measured.
"""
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
    bends = [int(x) for x in spec["bends"]["value"].split(",")]

    # Flat length: neutral line. A left bend has side A on its outside.
    flat = sum(legs)
    for b in bends:
        side_a = r + t if b > 0 else r
        flat += math.pi / 2 * (r + k * t) - 2 * side_a

    # Envelope: walk the profile and add the thickness on the left
    pos, step, pts = 0j, 1 + 0j, []
    for n, leg in enumerate(legs):
        end = pos + leg * step
        before = 0 if n == 0 else (r + t if bends[n - 1] > 0 else r)
        after = 0 if n == len(bends) else (r + t if bends[n] > 0 else r)
        for q in (pos + before * step, end - after * step):
            pts += [q, q + t * step * 1j]
        pos = end
        if n < len(bends):
            step *= 1j if bends[n] > 0 else -1j

    want = {
        "thickness": t, "inside_radius": r, "k_factor": k, "folded_width": w,
        "folded_x": max(q.real for q in pts) - min(q.real for q in pts),
        "folded_y": max(q.imag for q in pts) - min(q.imag for q in pts),
    }
    want.update(zip(("flat_small", "flat_middle", "flat_large"), sorted((t, w, flat))))
    for n in range(1, spec["hole_count"] + 1):
        h = spec[f"hole_{n}"]
        want[f"hole_{n}_diameter"] = HOLES[h["screw"], h["fit"]]
        want[f"hole_{n}_along"] = h["along"]
        want[f"hole_{n}_across"] = h["across"]
        if h["head"] == "countersunk":
            want[f"hole_{n}_sink_diameter"] = HEADS[h["screw"]]
            want[f"hole_{n}_sink_angle"] = h["angle"]
    return want


def check_bent(spec, measured, name):
    bad = 0
    want = expected_bent(spec)
    for key in sorted(want.keys() | measured.keys()):
        if key not in want or key not in measured:
            bad += 1
            print(f"{name}: {key} missing from the {'spec' if key not in want else 'model'}")
            continue
        tol = TOL_DEG if key.endswith("angle") else TOL_IN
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
    with open(results, newline="") as f:
        for row in csv.DictReader(f):
            if row["outcome"] != "PASS":
                print(f'{row["spec"]}: {row["outcome"]} ({row["detail"]})')
                continue
            spec = json.loads(Path(spec_dir, row["spec"]).read_text())
            if spec["part_type"] == "bent_bracket":
                bad += check_bent(spec, bent.get(row["spec"], {}), row["spec"])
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
