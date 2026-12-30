"""Propose the text of a revision row from what really changed between two forms.

    python tools/revision.py old/B-007.json specs/B-007.json --rev B --by YO

Prints one row: number, by, approved, date, description. An engineer edits and
approves it: the approval stays empty here on purpose. With --row the program
checks a finished description instead and fails if a change is not mentioned.
Uses only the Python standard library.
"""
import argparse
import json
import sys
from datetime import date
from pathlib import Path

NOT_GEOMETRY = ("request", "part_id")


def flat(spec):
    """{'plate_2 dx': 24, 'thickness': 0.25, ...} without sources and statuses."""
    out = {}
    for name, entry in spec.items():
        if name in NOT_GEOMETRY:
            continue
        if isinstance(entry, dict):
            for key, value in entry.items():
                if key not in ("status", "source"):
                    out[name if key == "value" else f"{name} {key}"] = value
        else:
            out[name] = entry
    return out


def changes(old, new):
    """(name, old value, new value). None means it did not exist."""
    a, b = flat(old), flat(new)
    found = [(k, a.get(k), b.get(k)) for k in [*a, *(k for k in b if k not in a)] if a.get(k) != b.get(k)]
    # A new or removed hole or plate is one change, not five
    result, done = [], set()
    for name, x, y in found:
        head = name.split(" ")[0]
        whole = head in old and head not in new or head in new and head not in old
        if whole:
            if head not in done:
                done.add(head)
                result.append((head, None if head in new else "there", "added" if head in new else None))
        elif not name.endswith("_count"):
            result.append((name, x, y))
    return result


def sentence(change):
    name, x, y = change
    text = name.upper().replace("_", " ")
    if x is None:
        return f"{text} ADDED"
    if y is None:
        return f"{text} REMOVED"
    return f"{text} WAS {x}"


def not_mentioned(found, row):
    text = " ".join(row.upper().replace("_", " ").split())
    return [c for c in found if c[0].upper().replace("_", " ") not in text]


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("old", type=Path)
    parser.add_argument("new", type=Path)
    parser.add_argument("--rev", default="A")
    parser.add_argument("--by", default="-")
    parser.add_argument("--row", help="finished description to check")
    a = parser.parse_args(argv)
    try:
        found = changes(json.loads(a.old.read_text(encoding="utf-8")), json.loads(a.new.read_text(encoding="utf-8")))
    except (OSError, ValueError) as error:
        print(f"STOPPED: {error}")
        return 1
    if not found:
        print("No change. No revision needed.")
        return 0
    if a.row:
        missing = not_mentioned(found, a.row)
        for c in missing:
            print("NOT MENTIONED:", sentence(c), f"(now {c[2]})" if c[1] is not None and c[2] is not None else "")
        print("Every change is in the row." if not missing else f"{len(missing)} of {len(found)} changes are missing.")
        return 1 if missing else 0
    print(f"{a.rev} | {a.by} | (approval) | {date.today()} | " + "; ".join(map(sentence, found)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
