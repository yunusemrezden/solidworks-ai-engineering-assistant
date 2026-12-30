"""Hole positions from a dimension chain, and a comparison with the real holes.

    python tools/hole_chain.py "2, 1'-6, 4@1'-0, 1'-6, 2" --total 7'-4
    python tools/hole_chain.py "1.5, 3@6, 1.5" --total 21 --dxf part.dxf --row y=2

N@P means N equal spaces, as on a drawing. The first number is the distance from
the edge to the first hole, the last one from the last hole to the other edge.
The chain must add up to the total: N x P is where drawings go wrong most often,
because N can mean holes or spaces. Uses only the Python standard library.
"""
import argparse
import re
import sys
from pathlib import Path

TOL = 0.002


class ChainError(Exception):
    pass


def inches(text):
    """12.5, 3/8, 1 1/2, 1-1/2, 2'-6, 2'-6 1/2\", 2'"""
    t = text.strip().replace('"', "").replace("\u2019", "'")
    feet = 0.0
    if "'" in t:
        head, t = t.split("'", 1)
        feet = float(head)
        t = t.strip().lstrip("-").strip()
        if not t:
            return feet * 12
    match = re.fullmatch(r"(?:(\d+)[ -]+)?(\d+)/(\d+)", t)
    if match and int(match[3]):
        return feet * 12 + int(match[1] or 0) + int(match[2]) / int(match[3])
    try:
        return feet * 12 + float(t)
    except ValueError:
        raise ChainError(f"{text.strip()!r} is not a size")


def chain(text):
    """(positions of the holes, whole length)."""
    steps = []
    for part in text.split(","):
        if "@" in part:
            n, pitch = part.split("@")
            if not n.strip().isdigit() or int(n) < 1:
                raise ChainError(f"{part.strip()!r}: write the number of spaces before @")
            steps += [inches(pitch)] * int(n)
        else:
            steps.append(inches(part))
    if len(steps) < 2 or min(steps) < 0:
        raise ChainError("a chain needs the distance to both edges")
    places, at = [], 0.0
    for s in steps:
        at += s
        places.append(at)
    return places[:-1], places[-1]


def compare(want, got, tol=TOL):
    """(wanted holes that are missing, holes that nobody asked for)."""
    left, missing = sorted(got), []
    for w in want:
        hit = min(left, key=lambda g: abs(g - w), default=None)
        if hit is None or abs(hit - w) > tol:
            missing.append(w)
        else:
            left.remove(hit)
    return missing, left


def dxf_holes(path, row):
    """Places along one row of round holes, from the lowest line end of the outline."""
    raw = Path(path).read_text(errors="replace").splitlines()
    pairs = [(raw[i].strip(), raw[i + 1].strip()) for i in range(0, len(raw) - 1, 2)]
    items, now = [], None
    for code, value in pairs:
        if code == "0":
            now = {"type": value}
            items.append(now)
        elif now is not None:
            now.setdefault(code, value)
    across, place = row.split("=")
    fixed, along = ("20", "10") if across.strip() == "y" else ("10", "20")
    lines = [i for i in items if i["type"] == "LINE" and i.get("8") != "ETCH"]
    if not lines:
        raise ChainError("no outline in the DXF file")
    low = {c: min(min(float(i[c]), float(i[str(int(c) + 1)])) for i in lines) for c in ("10", "20")}
    high = max(max(float(i[along]), float(i[str(int(along) + 1)])) for i in lines) - low[along]
    holes = [float(i[along]) - low[along] for i in items
             if i["type"] == "CIRCLE" and abs(float(i[fixed]) - low[fixed] - inches(place)) < TOL]
    return holes, high


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("chain")
    parser.add_argument("--total", help="length that the drawing gives")
    parser.add_argument("--dxf", type=Path)
    parser.add_argument("--row", help="which holes: y=2 or x=1.5, from the lower left corner")
    args = parser.parse_args()
    try:
        places, length = chain(args.chain)
        print(f"{len(places)} holes, chain length {length:g}")
        print("  " + "  ".join(f"{p:g}" for p in places))
        bad = False
        if args.total and abs(inches(args.total) - length) > TOL:
            print(f"MISMATCH: the chain adds up to {length:g}, the drawing says {inches(args.total):g}")
            bad = True
        if args.dxf:
            if not args.row:
                raise ChainError("--dxf needs --row")
            holes, real = dxf_holes(args.dxf, args.row)
            if abs(real - length) > TOL:
                print(f"MISMATCH: the part is {real:g} long")
                bad = True
            missing, extra = compare(places, holes)
            for text, some in (("missing in the part", missing), ("not in the chain", extra)):
                if some:
                    print(f"MISMATCH: {text}: " + "  ".join(f"{p:g}" for p in some))
                    bad = True
            print("holes agree" if not (missing or extra) else "")
        return 1 if bad else 0
    except (ChainError, OSError) as error:
        print(f"STOPPED: {error}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
