"""Springback of a formed bend with a large radius: tool radius and overbend.

First estimate, without a test piece:
    python tools/formed_bend.py --material A36 --thickness 0.25 --radius 6 --angle 90

After one test piece (radius of the tool, radius measured after release):
    python tools/formed_bend.py --thickness 0.25 --radius 6 --angle 90 \\
        --test-tool 5 --test-measured 5.4

For one hit with a radius tool, or for rolling. Not for bump bending, where
every hit is its own small air bend. Inside radii, inches and degrees.

R = radius to the middle of the sheet, Y = yield, E = elastic modulus:
    R_tool / R_part = 4 x^3 - 3 x + 1,   x = R_tool Y / (E T)
(Gardiner 1957, Machinery's Handbook 31.) The arc length does not change, so
angle_tool = angle_part R_part / R_tool.
Python standard library only.
"""
import argparse
import sys

# Yield low and high in psi, elastic modulus in psi. The low value is near the
# specified minimum, the high value is an EXAMPLE of a strong sheet.
MATERIALS = {
    "A36": (36000, 55000, 29.0e6),
    "304": (30000, 50000, 28.0e6),
    "5052-H32": (23000, 33000, 10.2e6),
}


def released(tool, strain):
    """Middle radius after release. strain = Y / (E T), per inch."""
    x = tool * strain
    if x >= 0.5:
        return float("inf")  # fully elastic, the sheet springs back flat
    return tool / (4 * x**3 - 3 * x + 1)


def tool_radius(part, strain):
    """Middle radius of the tool that leaves the wanted middle radius."""
    low, high = 0.0, min(part, 0.5 / strain)
    for _ in range(200):
        mid = (low + high) / 2
        if released(mid, strain) < part:
            low = mid
        else:
            high = mid
    return (low + high) / 2


def strain_from_test(tool, measured):
    """Y / (E T) of the real sheet from one test piece, middle radii."""
    if not 0 < tool < measured:
        raise ValueError("the measured radius must be larger than the tool radius")
    low, high = 0.0, 0.5 / tool
    for _ in range(200):
        mid = (low + high) / 2
        if released(tool, mid) < measured:
            low = mid
        else:
            high = mid
    return (low + high) / 2


def plan(radius, thickness, angle, strain):
    """Inside tool radius and angle under load for an inside radius and angle."""
    part = radius + thickness / 2
    tool = tool_radius(part, strain)
    return tool - thickness / 2, angle * part / tool


def main(argv=None):
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--material", choices=sorted(MATERIALS))
    for name in ("thickness", "radius", "angle"):
        p.add_argument(f"--{name}", type=float, required=True)
    p.add_argument("--test-tool", type=float, help="inside radius of the tool in the test")
    p.add_argument("--test-measured", type=float, help="inside radius of the test piece after release")
    a = p.parse_args(argv)
    if min(a.thickness, a.radius, a.angle) <= 0:
        print("Use positive sizes and angles.")
        return 1
    half = a.thickness / 2

    if a.test_tool and a.test_measured:
        try:
            strain = strain_from_test(a.test_tool + half, a.test_measured + half)
        except ValueError as error:
            print(f"ERROR: {error}")
            return 1
        cases = [("from the test piece", strain)]
    elif a.test_tool or a.test_measured:
        print("ERROR: give both --test-tool and --test-measured")
        return 1
    elif a.material:
        low, high, modulus = MATERIALS[a.material]
        cases = [(f"yield {low / 1000:g} ksi", low / modulus / a.thickness),
                 (f"yield {high / 1000:g} ksi", high / modulus / a.thickness)]
    else:
        print("ERROR: give --material, or the two test values")
        return 1

    print(f"Wanted: inside radius {a.radius:g}, angle {a.angle:g}, thickness {a.thickness:g}, R/T {a.radius / a.thickness:.1f}")
    for name, strain in cases:
        tool, load = plan(a.radius, a.thickness, a.angle, strain)
        print(f"  {name}: tool radius {tool:.3f}, bend to {load:.1f} degrees, springback {load - a.angle:.1f} degrees")
        if load > 180:
            print("  WARNING: more than 180 degrees under load. This tool cannot make the part in one hit.")
    if len(cases) == 2:
        print("ESTIMATE ONLY. Form one test piece and run this again with the two test values.")
    elif a.radius / a.thickness < 5 or not 0.5 <= a.radius / a.test_tool <= 2:
        print("WARNING: the test radius is far from this radius, or the radius is small. Make a closer test piece.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
