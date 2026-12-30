"""Is there room between two bends? Asked before SOLIDWORKS starts.

    python tools/bend_room.py --thickness 0.25 --radius 0.25 --height 1
    python tools/bend_room.py --thickness 0.25 --radius 0.125 --height 1.1 --die 1
    python tools/bend_room.py --spec specs/B-014.json

Two opposite bends close together (an offset, or joggle) are easy to draw and
hard to make. Each bend uses up thickness and radius, and the second bend has no
flat metal to lie on the die. The macro rejects such a leg. This script says why,
which radius would fit, and what to ask the press brake operator.

Calculated from geometry only. The operator decides what the machine can do.
"""
import argparse
import json
import math
import sys
from pathlib import Path

STRAIGHT = 2.0       # straight metal between two bends, x thickness, as in the macro
DIE = 6.0            # smallest die opening, x thickness, as in the macro


def numbers(text):
    return [float(v) for v in str(text).split(",")]


def legs_between(thickness, radius, legs, bends):
    """One entry for every leg that has a bend at both ends.

    Legs are measured on side A, from sharp corner to sharp corner. A bend to
    the left (+) has side A outside, so it also uses the thickness there.
    """
    result = []
    for i in range(1, len(legs) - 1):
        pair = bends[i - 1], bends[i]
        tans = [math.tan(math.radians(abs(b)) / 2) for b in pair]
        outside = thickness * sum(t for t, b in zip(tans, pair) if b > 0)
        straight = legs[i] - outside - radius * sum(tans)
        fits = (legs[i] - outside - STRAIGHT * thickness) / sum(tans)
        result.append({
            "leg": i + 1,
            "straight": straight,
            "needed": STRAIGHT * thickness,
            "largest_radius": fits,
            "largest_possible": (legs[i] - outside) / sum(tans),
            "offset": pair[0] * pair[1] < 0,
        })
    return result


def problems(thickness, radius, legs, bends):
    """Plain sentences for every leg without enough straight metal."""
    text = []
    for leg in legs_between(thickness, radius, legs, bends):
        if leg["straight"] >= leg["needed"] - 1e-9:
            continue
        kind = "opposite" if leg["offset"] else "same way"
        if leg["straight"] < 0:
            first = f"leg {leg['leg']} ({kind} bends) is {-leg['straight']:.3f} too short for the two bends"
        else:
            first = (f"leg {leg['leg']} ({kind} bends) has {leg['straight']:.3f} straight between the bends, "
                     f"{leg['needed']:.3f} is needed")
        if leg["largest_radius"] > 0:
            second = f"the largest inside radius that fits is {leg['largest_radius']:.3f}"
        else:
            second = "no inside radius fits this rule"
        ask = "ask the operator"
        if leg["offset"]:
            ask += " for an offset (joggle) die, which makes both bends in one stroke"
        text.append(f"{first}; {second}; {ask}. Do not change a written size")
    return text


def die_seat(thickness, radius, k_factor, leg, angles=(90, 90)):
    """Flat metal from the second bend line to the start of the first bend.

    At the second bend the sheet must reach the shoulder of the die, half an
    opening away. If the first bend starts before that, it falls into the die.
    `leg` is one entry of legs_between, `angles` are the first and second bend.
    """
    allowance = math.radians(abs(angles[1])) * (radius + k_factor * thickness)
    return leg["straight"] + allowance / 2


def check(spec):
    if spec.get("part_type") != "bent_bracket":
        return []
    return problems(float(spec["thickness"]["value"]), float(spec["inside_radius"]["value"]),
                    numbers(spec["legs"]["value"]), numbers(spec["bends"]["value"]))


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--spec", type=Path)
    parser.add_argument("--thickness", type=float)
    parser.add_argument("--radius", type=float)
    parser.add_argument("--height", type=float, help="overall height of an offset with two 90 degree bends")
    parser.add_argument("--die", type=float, help="die opening: does the second bend still lie on the die?")
    parser.add_argument("--k", type=float, default=0.44, help="K-factor for --die, 0.44 if not given")
    args = parser.parse_args()
    if args.spec:
        found = check(json.loads(args.spec.read_text(encoding="utf-8")))
    elif args.thickness and args.radius and args.height:
        t, r, h = args.thickness, args.radius, args.height
        leg = legs_between(t, r, [9, h - t, 9], [90, -90])[0]
        print(f"The two bends use {2 * (t + r):.3f} of {h:.3f}. Straight between them: {leg['straight']:.3f}")
        print(f"Largest inside radius with nothing straight between the bends: {leg['largest_possible']:.3f}")
        found = problems(t, r, [9, h - t, 9], [90, -90])
        if args.die:
            seat = die_seat(t, r, args.k, leg)
            print(f"Second bend: {seat:.3f} flat up to the first bend, half of the die is {args.die / 2:.3f}")
            if seat < args.die / 2:
                found.append(f"the first bend falls into the {args.die:g} die at the second bend. "
                             f"The die must not be wider than {2 * seat:.3f}")
    else:
        parser.error("give --spec, or --thickness, --radius and --height")
    for line in found:
        print("PROBLEM: " + line)
    if not found:
        print("OK: enough straight metal between the bends")
    return len(found)


if __name__ == "__main__":
    sys.exit(main())
