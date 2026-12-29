"""Real K-factor and springback from one test bend.

    python tools/calibrate.py --thickness 0.125 --radius 0.16 --blank 4 \\
        --leg1 2.11 --leg2 2.12 --bend-to 91 --measured 90

Cut a strip, measure its length (--blank), bend it once in the middle and
measure both legs on the outside, to the sharp corner. --radius is the inside
radius of the test piece, measured with a radius gauge. --bend-to is the bend
angle under load, --measured the angle after release. Inches and degrees.
Use the average of three strips. Python standard library only.
"""
import argparse
import math
import sys


def k_factor(thickness, radius, blank, leg1, leg2, angle):
    """K so that the calculated flat length equals the measured blank."""
    turn = math.radians(angle)
    setback = (radius + thickness) * math.tan(turn / 2)
    allowance = blank - (leg1 + leg2 - 2 * setback)
    return (allowance / turn - radius) / thickness


def bend_to(wanted, loaded, released):
    """Angle under load for another bend with the same material and tools."""
    return wanted * loaded / released


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    for name in ("thickness", "radius", "blank", "leg1", "leg2", "measured"):
        parser.add_argument(f"--{name}", type=float, required=True)
    parser.add_argument("--bend-to", type=float, help="bend angle under load, if known")
    a = parser.parse_args(argv)
    if min(a.thickness, a.radius, a.blank, a.leg1, a.leg2) <= 0 or not 5 <= a.measured <= 135:
        print("Use positive sizes and an angle of 5 to 135 degrees.")
        return 1

    k = k_factor(a.thickness, a.radius, a.blank, a.leg1, a.leg2, a.measured)
    # What a measuring error of 0.005 in the three lengths does to K
    error = 0.005 / (math.radians(a.measured) * a.thickness)
    print(f"K-factor: {k:.3f}  (0.005 in measuring error changes it by {error:.3f})")
    if not 0.3 <= k <= 0.5:
        print("WARNING: K is normally 0.3 to 0.5. Measure the strip again before you use this value.")
    if a.bend_to:
        print(f"Springback: {a.bend_to - a.measured:.2f} degrees")
        if a.bend_to < a.measured:
            print("WARNING: springback cannot be negative in air bending. Check the two angles.")
        else:
            for wanted in (45, 90, 120):
                print(f"  for {wanted} degrees, bend to {bend_to(wanted, a.bend_to, a.measured):.1f}")
    return 0 if 0.3 <= k <= 0.5 else 1


if __name__ == "__main__":
    sys.exit(main())
