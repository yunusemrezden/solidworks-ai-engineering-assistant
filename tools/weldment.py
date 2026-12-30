"""Plan a welded assembly of flat and bent plates from its form, before any CAD runs.

    python tools/weldment.py specs/W-001.json

Finds which plates touch, where the weld lines must be etched, which identical
pieces need their own drawing, the parts list and the text of every information
box. verify_weldment.py uses the same form to check what CAD really made.
Uses only the Python standard library. All sizes in inches.
"""
import json
import sys
from pathlib import Path

TOL = 1e-4
BLOCKING = ("scaled", "guessed")          # nobody has confirmed these
STATUSES = ("confirmed", "estimated", *BLOCKING)
QUESTIONS = ("etch_weld_lines", "etch_part_name", "etch_match_marks")
MARK = 0.375                              # length of an etched bend mark
DENSITY = {"A36": 0.284, "304": 0.289, "5052-H32": 0.097}      # lb/in3
METHODS = ("LASER CUT", "WATERJET", "SAW", "TUBE LASER", "PRESS BRAKE", "PRESS",
           "CNC MACHINE", "LATHE")


class PlanError(Exception):
    pass


# ---------- the form ----------

def value(spec, name):
    entry = spec.get(name)
    if not isinstance(entry, dict) or "value" not in entry:
        raise PlanError(f"{name} is missing")
    return entry["value"]


def is_bent(spec):
    """True if a piece has bends. Then the form also needs a K-factor."""
    return any(isinstance(e, dict) and "legs" in e for n, e in spec.items() if n.startswith("plate_"))


def check_status(spec):
    """Every entry has a status and a source. Returns the ones nobody confirmed."""
    names = ["material", "assembly_qty", "etch_margin", *QUESTIONS]
    if is_bent(spec):
        names += ["k_factor", "etch_bend_marks"]
    names += [f"plate_{n}" for n in range(1, count(spec, "plate_count", 1, 60) + 1)]
    names += [f"hole_{n}" for n in range(1, count(spec, "hole_count", 0, 200) + 1)]
    blocked = []
    for name in names:
        entry = spec.get(name)
        if not isinstance(entry, dict):
            raise PlanError(f"{name} is missing")
        if entry.get("status") not in STATUSES:
            raise PlanError(f"{name} has no valid status")
        if not entry.get("source"):
            raise PlanError(f"{name} has no source")
        if entry["status"] in BLOCKING:
            blocked.append(name)
    return blocked


def count(spec, name, low, high):
    n = spec.get(name)
    if not isinstance(n, int) or isinstance(n, bool) or not low <= n <= high:
        raise PlanError(f"{name} must be {low} to {high}")
    return n


class Box:
    def __init__(self, lo, hi):
        self.lo, self.hi = lo, hi


class Leg:
    """One flat part of a piece, where it sits in the welded assembly.

    A flat plate is one leg. Face A of a bent piece is the face that the path
    of the form runs on. tsign points from face A into the material.
    """
    def __init__(self, piece, number, lo, hi, axis, tsign):
        self.piece, self.number, self.lo, self.hi, self.axis, self.tsign = piece, number, lo, hi, axis, tsign
        self.u, self.v = [k for k in range(3) if k != axis]
        self.holes = []         # (u, v, diameter)
        self.along = None       # bent piece: axis of the path in this leg
        self.sign = 1           # and its direction
        self.dev = 0.0          # developed length where this leg starts
        self.soft = set()       # (axis, place) of the ends that go on into a bend

    def cut(self, k, high, other, other_high):
        """Size of the cut corner at this end of two directions, 0 if it is square."""
        ends = {k: high, other: other_high}
        if self.piece.bent or set(ends) != {self.u, self.v}:
            return 0.0
        return self.piece.clips.get((ends[self.u], ends[self.v]), 0.0)

    def edge(self, t, side):
        """Box of the leg where its face at one end of axis t touches something."""
        lo, hi = list(self.lo), list(self.hi)
        for k in range(3):
            if k != t:
                lo[k] += self.cut(k, False, t, side > 0)
                hi[k] -= self.cut(k, True, t, side > 0)
        return Box(lo, hi)

    @property
    def size(self):
        return self.hi[self.along] - self.lo[self.along]

    def start(self):
        return self.lo[self.along] if self.sign > 0 else self.hi[self.along]


class Bend:
    def __init__(self, before, after, centre, a_outside, dev):
        self.before, self.after, self.centre = before, after, centre
        self.a_outside = a_outside      # face A is the outside of this bend
        self.dev = dev                  # developed length at its middle


class Plate:
    def __init__(self, number, entry, k_factor=None):
        self.number = number
        self.description = entry.get("description", "PLATE")
        self.method = entry.get("method", "")
        self.bent = "legs" in entry
        self.bends = []
        self.clips = {}         # (u high, v high) -> size of a 45 degree cut corner
        if self.bent:
            self.fold(entry, k_factor)
        else:
            self.lo = [float(entry[k]) for k in ("x", "y", "z")]
            size = [float(entry[k]) for k in ("dx", "dy", "dz")]
            self.hi = [a + s for a, s in zip(self.lo, size)]
            if min(size) <= 0:
                raise PlanError(f"plate_{number}: every size must be larger than 0")
            order = sorted(size)
            if order[1] - order[0] < TOL:
                raise PlanError(f"plate_{number}: the thickness must be the smallest size")
            self.axis = size.index(order[0])
            self.thickness = order[0]
            self.legs = [Leg(self, 1, self.lo, self.hi, self.axis, -1)]
            self.read_clips(entry.get("clips", ""))
        self.lay_flat()
        self.etch_side = 0      # +1 = high side of the thickness axis, -1 = low side
        self.etch = []          # ((u, v), (u, v)) on the flat piece
        self.marks = []         # (text, u, v)
        self.item = 0
        self.name = ""

    def read_clips(self, text):
        """'0.5 -y -z' cuts 0.5 x 0.5 off the corner at low y and low z."""
        name = f"plate_{self.number}"
        for one in filter(None, (t.strip() for t in str(text).split(","))):
            words = one.split()
            if len(words) != 3:
                raise PlanError(f"{name}: a cut corner is written like 0.5 -y -z")
            size, ends = float(words[0]), dict(self.axis_of(w, name) for w in words[1:])
            leg = self.legs[0]
            if set(ends) != {leg.u, leg.v}:
                raise PlanError(f"{name}: a cut corner needs the two directions of the plate")
            if size <= 0:
                raise PlanError(f"{name}: a cut corner must be larger than 0")
            self.clips[ends[leg.u] > 0, ends[leg.v] > 0] = size
        u, v = self.legs[0].u, self.legs[0].v
        for end in (False, True):
            c = self.clips.get
            if c((False, end), 0) + c((True, end), 0) >= self.hi[u] - self.lo[u] - TOL or \
                    c((end, False), 0) + c((end, True), 0) >= self.hi[v] - self.lo[v] - TOL:
                raise PlanError(f"{name}: the cut corners leave no edge")

    def outline(self):
        """Corners of the flat piece, one after the other."""
        points = []
        for hu, hv in ((False, False), (True, False), (True, True), (False, True)):
            u, v = self.hi[self.u] if hu else self.lo[self.u], self.hi[self.v] if hv else self.lo[self.v]
            c = self.clips.get((hu, hv), 0.0)
            if not c:
                points.append((u, v))
                continue
            along_u, along_v = (u - c if hu else u + c, v), (u, v - c if hv else v + c)
            points += [along_v, along_u] if hu == hv else [along_u, along_v]
        return points

    def fold(self, entry, k_factor):
        """Legs and bends of the folded piece. Every bend is 90 degrees."""
        name = f"plate_{self.number}"
        self.thickness = t = float(entry["thickness"])
        self.radius = r = float(entry["radius"])
        self.k_factor = float(k_factor)
        length = float(entry["length"])
        if min(t, r, length) <= 0 or not 0 < self.k_factor <= 0.5:
            raise PlanError(f"{name}: thickness, radius and length must be larger than 0, k_factor up to 0.5")
        self.run = self.axis_of(entry["run"], name)[0]
        path = []
        for text in str(entry["legs"]).split(","):
            way, _, size = text.strip().partition(" ")
            path.append((*self.axis_of(way, name), float(size)))
        if not 2 <= len(path) <= 8:
            raise PlanError(f"{name}: legs needs 2 to 8 entries")
        taxis, tsign = self.axis_of(entry["side"], name)
        at = [float(entry[k]) for k in ("x", "y", "z")]
        corner, sides, turns = list(at), [], []
        for n, (axis, sign, size) in enumerate(path):
            if len({axis, taxis, self.run}) != 3:
                raise PlanError(f"{name}: leg {n + 1}, side and run must be three different directions")
            sides.append((taxis, tsign))
            if n + 1 < len(path):
                nxt = path[n + 1]
                if nxt[0] != taxis:
                    raise PlanError(f"{name}: legs {n + 1} and {n + 2} are not at 90 degrees")
                turns.append(nxt[1] == tsign)       # True: face A is outside
                taxis, tsign = axis, -sign if turns[-1] else sign
        self.legs, dev = [], 0.0
        allowance = 3.14159265358979 / 2 * (r + self.k_factor * t)
        for n, (axis, sign, size) in enumerate(path):
            back = [0.0 if not 0 <= k < len(turns) else r + t if turns[k] else r for k in (n - 1, n)]
            flat = size - sum(back)
            if flat <= TOL:
                raise PlanError(f"{name}: leg {n + 1} is shorter than its bends")
            lo, hi = [0.0] * 3, [0.0] * 3
            lo[self.run], hi[self.run] = at[self.run], at[self.run] + length
            ends = sorted((corner[axis] + sign * back[0], corner[axis] + sign * (size - back[1])))
            lo[axis], hi[axis] = ends
            ta, ts = sides[n]
            lo[ta], hi[ta] = sorted((corner[ta], corner[ta] + ts * t))
            leg = Leg(self, n + 1, lo, hi, ta, ts)
            leg.along, leg.sign, leg.dev = axis, sign, dev
            leg.soft = {(axis, round(e, 6)) for k, e in ((n - 1, corner[axis] + sign * back[0]),
                                                         (n, corner[axis] + sign * (size - back[1])))
                        if 0 <= k < len(turns)}
            self.legs.append(leg)
            dev += flat
            corner[axis] += sign * size
            if n < len(turns):
                centre = list(corner)
                centre[axis] -= sign * back[1]
                centre[path[n + 1][0]] += path[n + 1][1] * back[1]
                self.bends.append((n, centre, turns[n], dev + allowance / 2))
                dev += allowance
        self.bends = [Bend(self.legs[n], self.legs[n + 1], c, out, d) for n, c, out, d in self.bends]
        self.developed = dev
        for i, a in enumerate(self.legs):
            for b in self.legs[i + 2:]:
                if all(overlap(a, b, k) > TOL for k in range(3)):
                    raise PlanError(f"{name}: leg {b.number} runs into leg {a.number}")

    @staticmethod
    def axis_of(text, name):
        text = str(text).strip().lower()
        sign, letter = (-1, text[1:]) if text.startswith("-") else (1, text.lstrip("+"))
        if letter not in ("x", "y", "z"):
            raise PlanError(f"{name}: {text!r} is not a direction such as +x")
        return "xyz".index(letter), sign

    def lay_flat(self, fixed=None):
        """The flat piece. One leg stays where it is, the others turn into its plane."""
        if self.bent:
            longest = max(self.legs, key=lambda g: g.size)
            self.fixed = f = self.legs[fixed - 1] if fixed else longest
            self.axis = f.axis
            self.lo, self.hi = list(f.lo), list(f.hi)
            ends = [self.flat_place(0.0), self.flat_place(self.developed)]
            self.lo[f.along], self.hi[f.along] = sorted(ends)
        self.u, self.v = [k for k in range(3) if k != self.axis]
        self.holes = [(*self.on_flat(g, (u, v)), d) for g in self.legs for u, v, d in g.holes]

    def flat_place(self, dev):
        f = self.fixed
        return f.start() + f.sign * (dev - f.dev)

    def on_flat(self, leg, uv):
        """A point of a folded leg -> the two directions of the flat piece."""
        if not self.bent:
            return tuple(uv)
        at = dict(zip((leg.u, leg.v), uv))
        place = {self.run: at[self.run],
                 self.fixed.along: self.flat_place(leg.dev + leg.sign * (at[leg.along] - leg.start()))}
        return place[self.u], place[self.v]

    def bend_lines(self):
        """((u, v), (u, v)) of every bend line on the flat piece."""
        lines = []
        for b in self.bends:
            at = self.flat_place(b.dev)
            ends = [{self.run: e, self.fixed.along: at} for e in (self.lo[self.run], self.hi[self.run])]
            lines.append(tuple((e[self.u], e[self.v]) for e in ends))
        return lines

    def bend_is_up(self, bend):
        """Seen on the face that is etched, or on the high side if nothing is."""
        face_a = (self.etch_side or 1) == -self.fixed.tsign
        return face_a != bend.a_outside

    def size(self, k):
        return self.hi[k] - self.lo[k]

    def volume(self):
        area = sum(g.size * self.thickness for g in self.legs) if self.bent else self.size(self.u) * self.size(self.v)
        if self.bent:
            r, t = self.radius, self.thickness
            area += len(self.bends) * 3.14159265358979 / 4 * ((r + t) ** 2 - r ** 2)
            solid = area * self.size(self.run)
        else:
            solid = (area - sum(c * c / 2 for c in self.clips.values())) * self.thickness
        return solid - sum(3.14159265358979 * d * d / 4 for _, _, d in self.holes) * self.thickness


def read(spec):
    if spec.get("part_type") != "weldment" or spec.get("units") != "in":
        raise PlanError("part_type must be weldment and units must be in")
    plates = [Plate(n, spec[f"plate_{n}"], value(spec, "k_factor") if "legs" in spec[f"plate_{n}"] else None)
              for n in range(1, spec["plate_count"] + 1)]
    for p in plates:
        if p.method and any(m not in METHODS for m in p.method.split(" + ")):
            raise PlanError(f"plate_{p.number}: method must be one of {', '.join(METHODS)}, joined with +")
    for n in range(1, spec["hole_count"] + 1):
        h = spec[f"hole_{n}"]
        if not 1 <= h["plate"] <= len(plates):
            raise PlanError(f"hole_{n}: there is no plate {h['plate']}")
        p = plates[h["plate"] - 1]
        if p.bent != ("leg" in h):
            raise PlanError(f"hole_{n}: " + (f"plate {p.number} is bent, give the leg" if p.bent
                                             else f"plate {p.number} is flat, leave out the leg"))
        if not 1 <= h.get("leg", 1) <= len(p.legs):
            raise PlanError(f"hole_{n}: plate {p.number} has no leg {h['leg']}")
        g = p.legs[h.get("leg", 1) - 1]
        want = {"xyz"[g.u], "xyz"[g.v]}
        given = {k for k in "xyz" if k in h}
        if given != want:
            raise PlanError(f"hole_{n}: give {' and '.join(sorted(want))}, "
                            f"because plate {p.number} is thin in {'xyz'[g.axis]}")
        u, v, d = float(h["xyz"[g.u]]), float(h["xyz"[g.v]]), float(h["diameter"])
        gap = min(u - g.lo[g.u], g.hi[g.u] - u, v - g.lo[g.v], g.hi[g.v] - v) - d / 2
        if d <= 0 or gap <= 0:
            raise PlanError(f"hole_{n} is not inside plate {p.number}" + (" or touches a bend" if p.bent else ""))
        for (hu, hv), c in p.clips.items():
            au = p.hi[p.u] - u if hu else u - p.lo[p.u]
            av = p.hi[p.v] - v if hv else v - p.lo[p.v]
            if (au + av - c) / 2 ** .5 <= d / 2:
                raise PlanError(f"hole_{n} is not inside plate {p.number}, it meets a cut corner")
        for a, b, c in g.holes:
            if ((a - u) ** 2 + (b - v) ** 2) ** .5 < (c + d) / 2:
                raise PlanError(f"hole_{n} runs into another hole of plate {p.number}")
        g.holes.append((u, v, d))
    for p in plates:
        p.lay_flat()
    return plates


# ---------- which plates touch ----------

def overlap(a, b, k):
    return min(a.hi[k], b.hi[k]) - max(a.lo[k], b.lo[k])


def clip_polygon(points, k, limit, keep_low):
    """The part of a polygon on one side of a line."""
    out = []
    inside = lambda q: q[k] <= limit if keep_low else q[k] >= limit
    for a, b in zip(points, points[1:] + points[:1]):
        if inside(a):
            out.append(a)
        if inside(a) != inside(b):
            f = (limit - a[k]) / (b[k] - a[k])
            out.append(tuple(x + f * (y - x) for x, y in zip(a, b)))
    return out


def cut_plate_in_bend(piece, bend, plate):
    """The same question for a plate with cut corners that stands across the bend."""
    run = piece.run
    if min(piece.hi[run], plate.hi[run]) - max(piece.lo[run], plate.lo[run]) <= TOL:
        return False
    r, outer = piece.radius, piece.radius + piece.thickness
    ways = {bend.before.along: bend.before.sign, bend.after.along: -bend.after.sign}
    points = [(ways[plate.u] * (u - bend.centre[plate.u]), ways[plate.v] * (v - bend.centre[plate.v]))
              for u, v in plate.outline()]
    for k in (0, 1):
        points = clip_polygon(clip_polygon(points, k, 0.0, False), k, outer, True)
    area = abs(sum(a[0] * b[1] - b[0] * a[1] for a, b in zip(points, points[1:] + points[:1]))) / 2
    if area <= TOL * TOL:
        return False
    far = max((x * x + y * y) ** .5 for x, y in points)
    near = 0.0 if any(max(abs(x), abs(y)) < TOL for x, y in points) else min(
        nearest_to_zero(a, b) for a, b in zip(points, points[1:] + points[:1]))
    return near < outer - TOL and far > r + TOL


def nearest_to_zero(a, b):
    dx, dy = b[0] - a[0], b[1] - a[1]
    size = dx * dx + dy * dy
    t = min(1.0, max(0.0, -(a[0] * dx + a[1] * dy) / size)) if size else 0.0
    return ((a[0] + t * dx) ** 2 + (a[1] + t * dy) ** 2) ** .5


def in_bend(piece, bend, box):
    """True if a box reaches into the metal of a bend."""
    if min(piece.hi[piece.run], box.hi[piece.run]) - max(piece.lo[piece.run], box.lo[piece.run]) <= TOL:
        return False
    r, outer = piece.radius, piece.radius + piece.thickness
    near = far = 0.0
    for k, way in ((bend.before.along, bend.before.sign), (bend.after.along, -bend.after.sign)):
        a, b = sorted((way * (box.lo[k] - bend.centre[k]), way * (box.hi[k] - bend.centre[k])))
        a, b = max(a, 0.0), min(b, outer)
        if b - a <= TOL:
            return False
        near, far = near + a * a, far + b * b
    return near ** .5 < outer - TOL and far ** .5 > r + TOL


class BendBox:
    """The square around a bend, to compare two bends with each other."""
    def __init__(self, piece, bend):
        self.lo, self.hi = [0.0] * 3, [0.0] * 3
        self.lo[piece.run], self.hi[piece.run] = piece.lo[piece.run], piece.hi[piece.run]
        for k, way in ((bend.before.along, bend.before.sign), (bend.after.along, -bend.after.sign)):
            self.lo[k], self.hi[k] = sorted((bend.centre[k], bend.centre[k] + way * (piece.radius + piece.thickness)))


def collide(a, b):
    if any(all(overlap(g, h, k) > TOL for k in range(3)) for g in a.legs for h in b.legs):
        return True
    for p, q in ((a, b), (b, a)):
        if p.bends and q.clips and q.axis == p.run:
            if any(cut_plate_in_bend(p, x, q) for x in p.bends):
                return True
            continue
        others = q.legs + [BendBox(q, x) for x in q.bends]
        if any(in_bend(p, x, o) for x in p.bends for o in others):
            return True
    return False


def contacts(plates):
    """(leg a, leg b, axis, side of a) for every pair of flat faces that touch."""
    found = []
    for i, a in enumerate(plates):
        for b in plates[i + 1:]:
            if collide(a, b):
                raise PlanError(f"plate {a.number} and plate {b.number} run into each other")
            for g in a.legs:
                for h in b.legs:
                    over = [overlap(g, h, k) for k in range(3)]
                    touch = [k for k in range(3) if abs(over[k]) <= TOL]
                    if len(touch) == 1 and all(over[k] > TOL for k in range(3) if k != touch[0]):
                        k = touch[0]
                        side = 1 if abs(g.hi[k] - h.lo[k]) <= TOL else -1
                        one, two = g.edge(k, side), h.edge(k, -side)
                        if all(overlap(one, two, q) > TOL for q in range(3) if q != k):
                            found.append((g, h, k, side))
    return found


def check_connected(plates, touching):
    """A plate that touches nothing can not be welded: usually a wrong position."""
    group = {plates[0].number}
    grew = True
    while grew:
        grew = False
        for a, b, _, _ in touching:
            if (a.piece.number in group) != (b.piece.number in group):
                group |= {a.piece.number, b.piece.number}
                grew = True
    alone = [p.number for p in plates if p.number not in group]
    if alone:
        raise PlanError("these plates do not touch the others: " + ", ".join(map(str, alone)))


# ---------- etched weld lines ----------

def end_of(p, k, high, across, fixed):
    """Where the metal of p ends along k, on the line at this place across it."""
    short = max(p.cut(k, high, across, False) - (fixed - p.lo[across]),
                p.cut(k, high, across, True) - (p.hi[across] - fixed), 0.0)
    return p.hi[k] - short if high else p.lo[k] + short


def footprint_lines(p, part, margin, side):
    """Edges of the other plate on the broad face of p, kept away from cuts."""
    other = part.edge(p.axis, -side)
    box = [max(p.lo[p.u], other.lo[p.u]), max(p.lo[p.v], other.lo[p.v]),
           min(p.hi[p.u], other.hi[p.u]), min(p.hi[p.v], other.hi[p.v])]
    plate = [p.lo[p.u], p.lo[p.v], p.hi[p.u], p.hi[p.v]]
    raw = [((box[0], box[1]), (box[0], box[3])), ((box[2], box[1]), (box[2], box[3])),
           ((box[0], box[1]), (box[2], box[1])), ((box[0], box[3]), (box[2], box[3]))]
    lines = []
    for (u1, v1), (u2, v2) in raw:
        along = 1 if abs(u1 - u2) < TOL else 0        # 1: runs in v
        fixed = u1 if along else v1
        # A line on the plate edge would lie on the cut. The other edge of the
        # part is still drawn, so a part flush with the plate shows one line.
        if min(fixed - plate[1 - along], plate[3 - along] - fixed) < TOL:
            continue
        # Where the other piece starts to bend there is no edge to weld along
        if (p.u if along else p.v, round(fixed, 6)) in part.soft:
            continue
        start, end = (v1, v2) if along else (u1, u2)
        k, across = (p.v, p.u) if along else (p.u, p.v)
        start = max(start, end_of(p, k, False, across, fixed) + margin)
        end = min(end, end_of(p, k, True, across, fixed) - margin)
        for s, e in cut_at_holes(p, along, fixed, start, end, margin):
            if e - s >= margin:
                lines.append(((fixed, s), (fixed, e)) if along else ((s, fixed), (e, fixed)))
    return lines


def cut_at_holes(p, along, fixed, start, end, margin):
    parts = [(start, end)]
    for u, v, d in p.holes:
        across, centre = (u, v) if along else (v, u)
        reach = d / 2 + margin
        if abs(across - fixed) >= reach:
            continue
        half = (reach ** 2 - (across - fixed) ** 2) ** .5
        parts = [q for s, e in parts for q in ((s, min(e, centre - half)), (max(s, centre + half), e))
                 if q[1] - q[0] > TOL]
    return parts


def add_etch(plates, touching, margin):
    """Weld lines on the face that carries the most parts. Returns warnings."""
    warnings = []
    for p in plates:
        faces = {"A": [], "B": []}
        for a, b, k, side in touching:
            if p not in (a.piece, b.piece):
                continue
            leg, other, s = (a, b, side) if p is a.piece else (b, a, -side)
            if k == leg.axis:
                faces["A" if s == -leg.tsign else "B"].append((leg, other))
        if not faces["A"] and not faces["B"]:
            continue
        best, rest = ("A", "B") if len(faces["A"]) >= len(faces["B"]) else ("B", "A")
        base = p.fixed.tsign if p.bent else -1
        p.etch_side = -base if best == "A" else base
        if faces[rest]:
            left = ", ".join(str(n) for n in sorted({o.piece.number for _, o in faces[rest]}))
            warnings.append(f"plate {p.number} carries parts on both faces. A laser etches one face: "
                            f"no lines for plate {left}")
        for leg, other in faces[best]:
            # Two broad faces on each other: the outline of the smaller one
            for one, two in footprint_lines(leg, other, margin, -leg.tsign if best == "A" else leg.tsign):
                p.etch.append(tuple(sorted((p.on_flat(leg, one), p.on_flat(leg, two)))))
        p.etch = sorted(set(p.etch))
    return warnings


def add_bend_marks(plates, margin):
    """Short marks at both ends of every bend that reads UP on the etched face."""
    for p in plates:
        for bend, (one, two) in zip(p.bends, p.bend_lines()):
            if not p.bend_is_up(bend):
                continue
            k = 0 if p.run == p.u else 1
            fixed, start, end = one[1 - k], min(one[k], two[k]), max(one[k], two[k])
            size = end - start
            if size > 2 * (margin + MARK):
                starts = (start + margin, end - margin - MARK)
            elif size >= 2 * margin + MARK - 1e-6:
                starts = ((start + end - MARK) / 2,)
            else:
                starts = ()
            for q in starts:
                ends = [(q, fixed), (q + MARK, fixed)]
                p.etch.append(tuple(e if k == 0 else e[::-1] for e in ends))
        p.etch = sorted(set(p.etch))


# ---------- identical pieces, names, match marks ----------

def shape(p):
    """The same text for two plates that are the same piece of metal.

    A flat plate may be turned over, so a mirrored hole pattern is the same piece.
    """
    if p.bent:
        return bent_shape(p)
    a, b = p.size(p.u), p.size(p.v)
    turns = []
    for swap in (False, True):
        for fu in (False, True):
            for fv in (False, True):
                w, h = (b, a) if swap else (a, b)
                holes = []
                for u, v, d in p.holes:
                    s, t = u - p.lo[p.u], v - p.lo[p.v]
                    if swap:
                        s, t = t, s
                    s, t = (w - s if fu else s), (h - t if fv else t)
                    holes.append((round(s, 3) + 0.0, round(t, 3) + 0.0, round(d, 4)))
                cuts = []
                for (cu, cv), c in p.clips.items():
                    if swap:
                        cu, cv = cv, cu
                    cuts.append((cu != fu, cv != fv, round(c, 4)))
                turns.append((round(w, 4), round(h, 4), tuple(sorted(holes)), tuple(sorted(cuts))))
    return round(p.thickness, 4), min(turns)


def bent_shape(p):
    """A bent piece may be turned around, but its mirror image is another piece."""
    ways = []
    for face_a in (True, False):
        for forward in (True, False):
            legs = p.legs if forward else p.legs[::-1]
            bends = p.bends if forward else p.bends[::-1]
            first = p.legs[0]
            # Handedness of path, thickness and run: turning a piece never changes it
            order = (first.along, first.axis, p.run)
            hand = 1 if order in ((0, 1, 2), (1, 2, 0), (2, 0, 1)) else -1
            hand *= first.sign * first.tsign * (1 if face_a else -1) * (1 if forward else -1)
            holes = []
            for n, g in enumerate(legs):
                for u, v, d in g.holes:
                    at = {g.u: u, g.v: v}
                    s = g.sign * (at[g.along] - g.start())
                    run = at[p.run] - p.lo[p.run]
                    holes.append((n, round(s if forward else g.size - s, 3) + 0.0,
                                  round(run if hand > 0 else p.size(p.run) - run, 3) + 0.0, round(d, 4)))
            ways.append((tuple(round(g.size, 4) for g in legs),
                         tuple(b.a_outside == face_a for b in bends), tuple(sorted(holes))))
    return "bent", round(p.thickness, 4), round(p.radius, 4), round(p.size(p.run), 4), min(ways)


def number_items(plates, part_id):
    seen = []
    for p in plates:
        key = shape(p)
        if key not in seen:
            seen.append(key)
        p.item = seen.index(key) + 1
        p.name = f"{part_id}-{p.item}"


def letters(n):
    """AA, BB ... ZZ, then AB, AC ... I and O are left out: they look like 1 and 0."""
    abc = "ABCDEFGHJKLMNPQRSTUVWXYZ"
    if n < len(abc):
        return abc[n] * 2
    n -= len(abc)
    pairs = [x + y for i, x in enumerate(abc) for y in abc[i + 1:]]
    return pairs[n]


def add_marks(plates, touching):
    """The same letters on both sides of every joint between plates in one plane."""
    joints = {}
    for a, b, k, side in touching:
        if a.axis != b.axis or k == a.axis:
            continue
        # Bent pieces end to end touch with every leg: one mark, on the widest one
        other = a.u if k == a.v else a.v
        key = a.piece.number, b.piece.number, k
        if key not in joints or overlap(a, b, other) > overlap(*joints[key][:2], joints[key][4]) + TOL:
            joints[key] = (a, b, k, side, other)
    ordered = sorted(joints.values(), key=lambda c: (c[0].axis, c[0].lo[c[0].axis], c[2], max(c[0].lo[c[2]], c[1].lo[c[2]])))
    for n, (a, b, k, side, other) in enumerate(ordered):
        text = letters(n)
        one, two = a.edge(k, side), b.edge(k, -side)
        middle = (max(one.lo[other], two.lo[other]) + min(one.hi[other], two.hi[other])) / 2
        for leg, s in ((a, side), (b, -side)):
            place = leg.hi[k] - 1.25 if s > 0 else leg.lo[k] + 1.25
            leg.piece.marks.append((text, *leg.piece.on_flat(leg, (place, middle) if k == leg.u else (middle, place))))
    return len(ordered)


def split_marked(plates):
    """Identical pieces with their own marks get _1, _2, _3 and quantity 1."""
    for item in sorted({p.item for p in plates}):
        same = [p for p in plates if p.item == item]
        if len(same) > 1 and any(p.marks for p in same):
            for n, p in enumerate(same, 1):
                p.name += f"_{n}"


# ---------- parts list and information boxes ----------

def fraction(x):
    for bottom in (1, 2, 4, 8, 16, 32, 64):
        top = x * bottom
        if abs(top - round(top)) < 1e-6:
            whole, rest = divmod(round(top), bottom)
            text = f"{rest}/{bottom}" if rest else ""
            return f"{whole} {text}".strip() if whole else text
    return f"{x:.3f}"


def weight(p, material):
    return p.volume() * DENSITY[material]


def parts_list(plates, part_id, material, qty):
    rows = []
    for item in sorted({p.item for p in plates}):
        same = [p for p in plates if p.item == item]
        texts = {p.description for p in same}
        if len(texts) > 1:
            raise PlanError(f"item {item} has different descriptions: {', '.join(sorted(texts))}")
        rows.append({"item": item, "name": f"{part_id}-{item}", "description": same[0].description, "qty": len(same),
                     "total": len(same) * qty, "weight_each": round(weight(same[0], material), 2)})
    return rows


def boxes(plates, material, qty):
    """One box for every different drawing. Their quantities add up to the list."""
    done, result = set(), []
    for p in plates:
        if p.name in done:
            continue
        done.add(p.name)
        n = sum(q.name == p.name for q in plates)
        result.append({"plate": p.number, "item": p.item, "name": p.name, "qty": n,
                       "text": [f"PART: {p.name}", f"MATERIAL: {material}",
                                f'PROFILE: {fraction(p.thickness)}" PLATE',
                                f"QTY: {n}*{qty} ={n * qty}"] + ([p.method] if p.method else [])})
    return result


def plan(spec, fixed=None):
    """fixed = {plate: leg} says which leg CAD keeps in place when it unfolds."""
    blocked = check_status(spec)
    material, qty = str(value(spec, "material")), value(spec, "assembly_qty")
    if material not in DENSITY:
        raise PlanError(f"material must be one of {', '.join(DENSITY)}")
    if not isinstance(qty, int) or qty < 1:
        raise PlanError("assembly_qty must be a whole number")
    margin = float(value(spec, "etch_margin"))
    if margin < 0.125:
        raise PlanError("etch_margin must be at least 0.125")
    answers = {q: value(spec, q) for q in QUESTIONS}
    if is_bent(spec):
        answers["etch_bend_marks"] = value(spec, "etch_bend_marks")
    if any(a not in ("yes", "no") for a in answers.values()):
        raise PlanError("answer the etch questions with yes or no")

    plates = read(spec)
    for number, leg in (fixed or {}).items():
        plates[number - 1].lay_flat(leg)
    touching = contacts(plates)
    check_connected(plates, touching)
    number_items(plates, spec["part_id"])
    warnings = add_etch(plates, touching, margin) if answers["etch_weld_lines"] == "yes" else []
    if material == "5052-H32" and any(p.etch for p in plates):
        warnings.append("aluminum: a long etched line can start a crack. Ask before etching")
    if answers.get("etch_bend_marks") == "yes":
        add_bend_marks(plates, margin)
    for p in plates:
        if p.bent and p.method and not {"PRESS BRAKE", "PRESS"} & set(p.method.split(" + ")):
            warnings.append(f"plate {p.number} is bent, but its method is {p.method}")
        short = [str(g.number) for g in p.legs if p.bent and g.size < 3 * p.thickness]
        if short:
            warnings.append(f"plate {p.number}: leg {', '.join(short)} is short. Ask if the press brake can hold it")
    if answers["etch_match_marks"] == "yes":
        add_marks(plates, touching)
        split_marked(plates)
    rows, notes = parts_list(plates, spec["part_id"], material, qty), boxes(plates, material, qty)
    for row in rows:
        if sum(b["qty"] for b in notes if b["item"] == row["item"]) != row["qty"]:
            raise PlanError(f"item {row['item']}: the boxes do not add up to the parts list")
    return {"plates": plates, "contacts": touching, "blocked": blocked, "warnings": warnings,
            "parts_list": rows, "boxes": notes, "assembly_qty": qty, "material": material,
            "etch_name": answers["etch_part_name"] == "yes",
            "weight": round(sum(weight(p, material) for p in plates), 2)}


def show(result):
    print("ITEM  NAME                DESCRIPTION            QTY  TOTAL  LB EACH")
    for r in result["parts_list"]:
        print(f"{r['item']:>4}  {r['name']:<18}  {r['description']:<20} {r['qty']:>5} {r['total']:>6} {r['weight_each']:>8}")
    print(f"One assembly: {result['weight']} lb, {len(result['contacts'])} places where plates touch\n")
    for b in result["boxes"]:
        p = result["plates"][b["plate"] - 1]
        if p.bent:
            size = [p.size(k) for k in (p.run, p.fixed.along)]
            print(f"  bent, {len(p.bends)} x 90, flat {size[0]:.3f} x {size[1]:.3f}, K {p.k_factor:g}: ", end="")
        print(" | ".join(b["text"]), f"| etched lines {len(p.etch)}, marks {' '.join(m[0] for m in p.marks) or '-'}")
    for w in result["warnings"]:
        print("WARNING:", w)
    if result["blocked"]:
        print("BLOCKED, not confirmed:", ", ".join(result["blocked"]))


def main(path):
    try:
        result = plan(json.loads(Path(path).read_text(encoding="utf-8")))
    except (PlanError, KeyError, TypeError, ValueError) as error:
        print(f"STOPPED: {error}")
        return 1
    show(result)
    return 1 if result["blocked"] else 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    sys.exit(main(sys.argv[1]))
