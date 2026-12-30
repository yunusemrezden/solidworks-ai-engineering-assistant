"""Written request in, checked part and drawing out.

    python tools/make_bracket.py "Hat bracket, 3/16 thick, ..."
    python tools/make_bracket.py --ai "claude -p" "Hat bracket, ..."
    python tools/make_bracket.py --ai "ollama run llama3.1" "Hat bracket, ..."
    python tools/make_bracket.py --spec specs/B-007.json
    python tools/make_bracket.py --answer answer.txt "Hat bracket, ..."

Without --ai the prompt goes to the clipboard: paste it into any AI chat, copy
the answer and press Enter. With --ai the prompt is sent to that command.

The AI only fills in a form. This script checks every value the AI calls
"confirmed" against the request, and an engineer approves the form before
SOLIDWORKS starts. Uses only the Python standard library.
"""
import argparse
import json
import re
import shlex
import subprocess
import sys
import tempfile
import time
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
import bend_room
import weldment

MACRO = ROOT / "macro" / "SheetMetalSpecRunner.swp"
STATUSES = ("confirmed", "estimated", "scaled", "guessed")
INPUTS = {
    "l_bracket": ["base_length", "base_width", "thickness", "inside_radius",
                  "k_factor", "flange_length", "bend_angle"],
    "bent_bracket": ["thickness", "inside_radius", "k_factor", "width", "legs", "bends"],
    "tray": ["base_length", "base_width", "thickness", "inside_radius", "k_factor", "flanges"],
    "weldment": ["material", "assembly_qty", "etch_margin", "etch_weld_lines", "etch_part_name",
                 "etch_match_marks"],
}
# Word that must be in the request before a material counts as confirmed
MATERIALS = {"A36": "a36", "304": "304", "5052-H32": "5052"}
OPTIONS = ("relief", "weld_gap", "material", "tol_linear", "tol_angle")
HOLE_NUMBERS = ("along", "across", "x", "y", "length", "angle")


class SpecError(Exception):
    pass


# ---------- the request and the AI ----------

def build_prompt(request):
    rules = (ROOT / "docs" / "AI_INSTRUCTIONS.md").read_text(encoding="utf-8")
    return f"{rules}\n\n---\n\nRequest:\n{request}\n\nReturn only the JSON object.\n"


def ask_command(command, prompt):
    parts = shlex.split(command)
    # On Windows many tools are .cmd files, which only start through cmd
    if sys.platform == "win32":
        parts = ["cmd", "/c", *parts]
    try:
        done = subprocess.run(parts, input=prompt, capture_output=True,
                              text=True, encoding="utf-8", timeout=600)
    except FileNotFoundError:
        raise SpecError(f"AI command not found: {command}")
    except subprocess.TimeoutExpired:
        raise SpecError("the AI command took longer than 10 minutes")
    if done.returncode:
        raise SpecError(f"AI command failed: {(done.stderr or done.stdout).strip()[:300]}")
    return done.stdout


def ask_clipboard(prompt):
    if sys.platform != "win32":
        raise SpecError("the clipboard mode needs Windows, use --ai or --spec")
    subprocess.run("clip", input=prompt, encoding="utf-16", check=True)
    print("The prompt is on the clipboard. Paste it into any AI chat.")
    input("Copy the AI's whole answer, then press Enter here... ")
    done = subprocess.run(["powershell", "-NoProfile", "-Command",
                           "[Console]::OutputEncoding=[Text.Encoding]::UTF8; Get-Clipboard -Raw"],
                          capture_output=True, encoding="utf-8")
    return done.stdout


def find_json(answer):
    start, end = answer.find("{"), answer.rfind("}")
    if start < 0 or end < start:
        raise SpecError("the answer holds no JSON object")
    try:
        return json.loads(answer[start:end + 1])
    except json.JSONDecodeError as error:
        raise SpecError(f"the answer is not valid JSON: {error}")


def ask_until_valid(ask, prompt, request, tries=3):
    """Ask again when the form itself is wrong, with the reason.

    Only errors of the form go back to the AI. A size that does not work is a
    question for the engineer: an AI would "repair" it by changing the size.
    """
    question = prompt
    for attempt in range(1, tries + 1):
        answer = ask(question)
        try:
            spec = find_json(answer)
            spec["request"] = request
            entries(spec)
            return spec
        except SpecError as error:
            print(f"Answer {attempt} of {tries} is not a valid form: {error}")
            if attempt == tries:
                raise
            question = (f"{prompt}\n---\n\nYour last answer was:\n{answer}\n\nIt was refused: {error}\n"
                        "Correct only that. Do not change any size. Return the whole JSON object.\n")


# ---------- checks ----------

def numbers_in(text):
    """All numbers in a text, with 3/16 and 1 1/2 read as fractions."""
    found = set()

    def fraction(match):
        whole, top, bottom = match.groups()
        if int(bottom):
            found.add(int(whole or 0) + int(top) / int(bottom))
        return " "

    rest = re.sub(r"(?:(\d+)[ -])?(\d+)/(\d+)", fraction, text)
    found.update(float(n) for n in re.findall(r"\d*\.\d+|\d+", rest))
    return found


def entries(spec):
    """(name, entry, numbers it claims) for every input and hole."""
    kind = spec.get("part_type")
    if kind not in INPUTS:
        raise SpecError(f"part_type must be one of {', '.join(INPUTS)}")
    if spec.get("units") != "in":
        raise SpecError("units must be in")
    if not re.fullmatch(r"[A-Za-z0-9_-]{1,40}", str(spec.get("part_id", ""))):
        raise SpecError("part_id may use letters, digits, _ and -")

    names = list(INPUTS[kind])
    if kind == "weldment":
        plates = spec.get("plate_count")
        if not isinstance(plates, int) or not 1 <= plates <= 60:
            raise SpecError("plate_count must be 1 to 60")
        if weldment.is_bent(spec):
            names += ["k_factor", "etch_bend_marks"]
        names += [f"plate_{n}" for n in range(1, plates + 1)]
    if kind != "l_bracket":
        count, most = spec.get("hole_count"), 200 if kind == "weldment" else 20
        if not isinstance(count, int) or not 0 <= count <= most:
            raise SpecError(f"hole_count must be 0 to {most}")
        names += [name for name in OPTIONS if name in spec and name not in names]
        names += [f"hole_{n}" for n in range(1, count + 1)]

    result = []
    for name in names:
        entry = spec.get(name)
        if not isinstance(entry, dict):
            raise SpecError(f"{name} is missing")
        if entry.get("status") not in STATUSES:
            raise SpecError(f"{name} has no valid status")
        if not entry.get("source"):
            raise SpecError(f"{name} has no source")
        if name.startswith("plate_"):
            # The request states the sizes. The position is often calculated,
            # so tools/weldment.py checks that the plates really touch
            if "legs" in entry:
                claimed = [entry.get(k) for k in ("length", "thickness", "radius")]
                claimed += [t.split()[-1] for t in str(entry["legs"]).split(",") if t.strip()]
            else:
                claimed = [entry.get(k) for k in ("dx", "dy", "dz")]
                claimed += [t.split()[0] for t in str(entry.get("clips", "")).split(",") if t.strip()]
        elif kind == "weldment" and name.startswith("hole_"):
            claimed = [entry.get("diameter")]
        elif name.startswith("hole_"):
            claimed = [entry[k] for k in HOLE_NUMBERS if k in entry]
        elif name == "material" or name.startswith("etch_") and name != "etch_margin":
            claimed = []
        else:
            value = entry.get("value")
            claimed = value.split(",") if isinstance(value, str) else [value]
        try:
            claimed = [abs(float(v)) for v in claimed]
        except (TypeError, ValueError):
            raise SpecError(f"{name} holds something that is not a number")
        result.append((name, entry, claimed))
    return result


def distrust(spec, request):
    """Turn a 'confirmed' value into 'guessed' if the request never states it."""
    stated = numbers_in(request)
    changed = []
    for name, entry, claimed in entries(spec):
        missing = [v for v in claimed if not any(abs(v - s) < 1e-4 for s in stated)]
        if entry["status"] == "confirmed" and missing:
            entry["status"] = "guessed"
            entry["source"] = "AI said confirmed, but the request does not state " + \
                              ", ".join(f"{v:g}" for v in missing)
            changed.append(name)
    material = spec.get("material")
    if material and material["status"] == "confirmed":
        word = MATERIALS.get(str(material.get("value")).upper(), str(material.get("value")))
        if word.lower() not in request.lower():
            material["status"] = "guessed"
            material["source"] = "AI said confirmed, but the request does not name this material"
            changed.append("material")
    return changed


def describe(entry):
    if "value" in entry:
        return str(entry["value"])
    if "dx" in entry:
        return (f"{entry.get('description', '')} {entry['dx']} x {entry['dy']} x {entry['dz']}, "
                f"at {entry['x']}, {entry['y']}, {entry['z']}")
    if "legs" in entry:
        return (f"{entry.get('description', '')} {entry['thickness']} thick, legs {entry['legs']}, "
                f"{entry['length']} long, at {entry['x']}, {entry['y']}, {entry['z']}")
    if "plate" in entry:
        place = ", ".join(f"{k} {entry[k]}" for k in "xyz" if k in entry)
        return f"plate {entry['plate']}, dia {entry['diameter']}, at {place}"
    size = f"{entry['screw']} {entry['fit']} {entry['head']}"
    if "length" in entry:
        size += f" {entry['length']} {entry.get('direction', '')}"
    if "x" in entry:
        return f"{size}, at {entry['x']} x {entry['y']}"
    return f"{size}, leg {entry['leg']}{entry['face']}, at {entry['along']} x {entry['across']}"


def review(spec, ask=input):
    """Show the form. The engineer approves it or stops."""
    if spec["part_type"] == "weldment":
        try:
            weldment.show(weldment.plan(spec))
        except (weldment.PlanError, KeyError, TypeError, ValueError) as error:
            raise SpecError(f"the plates do not fit: {error}")
    room = bend_room.check(spec)
    if room:
        raise SpecError("the bends are too close: " + " | ".join(room))
    print(f"\n{spec['part_id']}: {spec.get('request', '')}\n")
    for name, entry, _ in entries(spec):
        mark = {"confirmed": " ", "estimated": "~", "scaled": "#", "guessed": "?"}[entry["status"]]
        print(f" {mark} {name:<15}{describe(entry):<48}{entry['source']}")
    print("\n ~ estimated   # scaled from a picture, ask before cutting   ? guessed, needs your decision\n")

    guessed = [e for _, e, _ in entries(spec) if e["status"] in ("guessed", "scaled")]
    question = "Build this part? [y/N] "
    if guessed:
        question = f"Approve the {len(guessed)} guessed or scaled value(s) and build? [y/N] "
    if ask(question).strip().lower() not in ("y", "yes", "e", "evet"):
        return False
    for entry in guessed:
        old = entry["status"]
        entry["status"] = "confirmed"
        entry["source"] = f"approved by engineer {date.today()} (was {old}: {entry['source']})"
    return True


def write_spec(spec):
    path = ROOT / "specs" / f"{spec['part_id']}.json"
    if path.exists():
        n = 2
        while (ROOT / "specs" / f"{spec['part_id']}-{n}.json").exists():
            n += 1
        spec["part_id"] = f"{spec['part_id']}-{n}"
        path = ROOT / "specs" / f"{spec['part_id']}.json"
    # The macro reads plain text: no line breaks, quotes or braces in values
    clean = json.loads(json.dumps(spec), object_hook=lambda d: {
        k: re.sub(r'["{}\s]+', " ", v).strip() if isinstance(v, str) else v for k, v in d.items()})
    lines = [f"  {json.dumps(k)}: {json.dumps(v)}" for k, v in clean.items()]
    path.write_text("{\n" + ",\n".join(lines) + "\n}\n", encoding="ascii")
    return path


# ---------- SOLIDWORKS ----------

VBS = '''On Error Resume Next
Dim sw, ok
Set sw = GetObject(, "SldWorks.Application")
If Err.Number <> 0 Then
  Err.Clear
  Set sw = CreateObject("SldWorks.Application")
End If
If Err.Number <> 0 Then WScript.Echo "SOLIDWORKS did not start: " & Err.Description : WScript.Quit 1
sw.Visible = True
n = 0
Do While n < 120
  If sw.StartupProcessCompleted Then Exit Do
  WScript.Sleep 1000
  n = n + 1
Loop
Err.Clear
' Without this SOLIDWORKS closes again when the script ends
sw.UserControl = True
If sw.GetDocumentCount > 0 Then WScript.Echo "Close all SOLIDWORKS documents first." : WScript.Quit 1
ok = sw.RunMacro(WScript.Arguments(0), "modSpecRunner", "RunAllSpecs")
If Err.Number <> 0 Then WScript.Echo "Macro error: " & Err.Description : WScript.Quit 1
If ok = False Then WScript.Echo "SOLIDWORKS could not run the macro." : WScript.Quit 1
'''


def run_solidworks(spec_path):
    if sys.platform != "win32":
        raise SpecError("SOLIDWORKS needs Windows. The spec is ready in specs/")
    if not MACRO.exists():
        raise SpecError(f"{MACRO} not found, see 'Set up' in the README")
    before = {p.name for p in (ROOT / "output").glob("*")} if (ROOT / "output").exists() else set()
    request = ROOT / "specs" / "run_only.txt"
    request.write_text(spec_path.name + "\n", encoding="ascii")

    with tempfile.TemporaryDirectory() as folder:
        script = Path(folder) / "run.vbs"
        script.write_text(VBS, encoding="ascii")
        print("SOLIDWORKS is building the part...")
        done = subprocess.run(["cscript", "//nologo", str(script), str(MACRO)],
                              capture_output=True, text=True, timeout=900)
    if done.returncode:
        request.unlink(missing_ok=True)
        raise SpecError(done.stdout.strip() or done.stderr.strip())

    for _ in range(60):
        new = [p for p in (ROOT / "output").glob("*")
               if p.is_dir() and p.name not in before and (p / "run_log.txt").exists()]
        if new and "COMPLETE" in (new[0] / "run_log.txt").read_text():
            return new[0]
        time.sleep(1)
    raise SpecError("no finished run found in output/")


def main():
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("request", nargs="?", help="the part in plain words")
    parser.add_argument("--ai", metavar="COMMAND", help="command that reads the prompt and prints the answer")
    parser.add_argument("--answer", type=Path, help="file with the AI's answer, no AI is started")
    parser.add_argument("--no-open", action="store_true", help="do not open the finished drawing")
    parser.add_argument("--spec", type=Path, help="use an existing spec file, no AI")
    parser.add_argument("--no-cad", action="store_true", help="stop after writing the spec")
    args = parser.parse_args()

    try:
        if args.spec:
            path = args.spec.resolve()
            if path.parent != ROOT / "specs":
                raise SpecError("the spec must be in the specs folder")
            entries(json.loads(path.read_text(encoding="utf-8")))
        else:
            request = args.request or input("Describe the part: ").strip()
            if not request:
                raise SpecError("no request given")
            prompt = build_prompt(request)
            if args.answer:
                spec = ask_until_valid(lambda q: args.answer.read_text(encoding="utf-8"), prompt, request, 1)
            elif args.ai:
                spec = ask_until_valid(lambda q: ask_command(args.ai, q), prompt, request)
            else:
                spec = ask_until_valid(ask_clipboard, prompt, request)
            distrust(spec, request)
            if not review(spec):
                print("Stopped. Nothing was built.")
                return 1
            path = write_spec(spec)
            print(f"Spec: {path}")
        if args.no_cad:
            return 0

        folder = run_solidworks(path)
        print((folder / "run_log.txt").read_text())
        sys.path.insert(0, str(ROOT / "tools"))
        import verify_results
        mismatches = verify_results.main(ROOT / "specs", folder / "results.csv")
        for report in folder.glob("*_report.md"):
            for line in report.read_text().splitlines():
                if line.startswith(("- Weight", "- Force", "- Die", "- WARNING")):
                    print(line[2:])
        pdf = next(folder.glob("*.pdf"), None)
        print(f"Results: {folder}")
        if pdf and not args.no_open:
            import os
            os.startfile(pdf)
        return mismatches
    except (SpecError, OSError) as error:
        print(f"STOPPED: {error}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
