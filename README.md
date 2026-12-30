# SOLIDWORKS AI Engineering Assistant

**From a written request to a checked sheet metal part, flat pattern and drawing.**

Describe a bracket, a tray or a welded assembly in plain words. An AI assistant fills in a small form. An engineer approves it. A deterministic VBA macro then builds the part in SOLIDWORKS, reads the finished model back, compares it with the request, and makes the flat pattern DXF and the drawing.

The AI never touches the CAD model, and the engineer decides what is right.

![B-007: drawing made by the macro](images/B-007-drawing.png)

```
request -> AI -> form (JSON) -> engineer approves -> VBA engine -> part, STEP, flat DXF, drawing PDF
                                                                        |
                                  report <- compare with the form <- read model and drawing back
```

## What's new

- **30 December 2026:** one command goes from the written request to the drawing and starts SOLIDWORKS itself. Two bends that are too close together are stopped before that, with the radius that would fit.
- **30 December 2026:** flat plates in welded assemblies are sheet metal too, the macro reads its own cut list back before it saves, and wrong values are tested on a welded assembly in SOLIDWORKS.
- **29 December 2026:** welded assemblies of flat and bent plates, gussets with cut corners, and the other hand of a part from one form.
- **28 December 2026:** bent brackets, trays, automatic drawings, flat pattern DXF files and a press brake estimate.

Every upload is listed in [the changelog](CHANGELOG.md).

## Example

> Hat bracket with four 90 degree bends, 3/16 thick, 3/16 inside radius, 4 wide. Feet 2.5, walls 2.5, top 5. One 1/4 slot, 1 inch long, across each foot. In the top, two 1/4 flat head screws and one 5/16 clearance hole in the middle. A36 steel.

That request became [this form](specs/B-007.json), [this drawing](results/B-007.pdf), [this flat pattern](results/B-007_flat.dxf) and [this report](results/B-007_report.md). SOLIDWORKS needed 14 seconds.

## Results

The bracket and tray specs, SOLIDWORKS 2026 SP2.1, 28 December 2026:

| Spec | Request | Outcome | Flat length, expected / measured (in) |
|---|---|---|---|
| B-001 | Step bracket, 3 bends, 5 holes, 2 countersunk | **PASS** | 11.39735 / 11.39735 |
| B-002 | Hat bracket, 4 bends, 2 holes | **PASS** | 8.57235 / 8.57235 |
| B-003 | Flat head screw in 1/16 sheet | **REJECTED**, countersink too deep | not built |
| B-004 | Hole too close to a bend | **REJECTED** | not built |
| B-005 | Adjustable Z bracket, 3 slots | **PASS** | 6.81549 / 6.81549 |
| B-006 | Slot too long for its leg | **REJECTED** | not built |
| B-007 | Hat bracket, 4 bends, 2 slots, 3 holes | **PASS** | 14.44646 / 14.44646 |
| B-008 | Offset bracket, bends of 45, 45 and 60 degrees | **PASS** | 11.80786 / 11.80786 |
| B-009 | Hook, bends of 30, 120, 22.5 and 135 degrees | **PASS** | 12.13873 / 12.13873 |
| B-010 | Triangle that closes on itself | **REJECTED**, leg 4 runs into leg 1 | not built |
| B-011 | Cover, 2 bends down and 1 up, off-centre holes | **PASS** | 11.49975 / 11.49975 |
| B-012 | Shallow channel, 304 stainless | **PASS**, 3 bending warnings | 4.00000 / 4.00000 |
| B-013 | Titanium, not in the material table | **REJECTED** | not built |
| B-014 | Offset with two bends too close together | **REJECTED**, run on 30 December | not built |
| T-001 | Tray, 4 flanges, 4 holes, corner relief and weld gap 0.1 | **PASS** | 10.56549 / 10.56549 |
| T-002 | Tray, 3 flanges of different height, 1 slot, 1 hole | **PASS** | 11.78274 / 11.78274 |
| T-003 | Corner guard, 2 flanges, 304 stainless | **PASS**, 1 bending warning | 5.03274 / 5.03274 |
| T-004 | Tray with flanges that are too short | **REJECTED** | not built |
| L-001 | L bracket, 10 x 6 base | **PASS** | 7.95387 / 7.95387 |
| L-002 | L bracket, 4 x 3 base | **PASS** | 5.44096 / 5.44096 |
| L-003 | "medium gauge", so the thickness is a guess | **BLOCKED** until confirmed | not built |
| L-004 | K-factor of 0.9 | **REJECTED** | not built |

Reports, STEP files, DXF files and drawings are in [`results/`](results).

![B-009: four bends at four different angles](images/B-009-drawing.png)

![B-012: information box with springback, and a bending warning](images/B-012-drawing.png)

![T-001: tray with obround corner reliefs](images/T-001-drawing.png)

![B-011: flat pattern turned so that most bends go up, with magenta etch marks](images/B-011-drawing.png)

## Welded assemblies

> Stiffened angle, A36 steel, 1 needed. One 1/4 formed angle 24 long, 6 deep and 10 high, 1/4 inside radius. Three 1/4 gussets 6 x 8 in the corner, welded to both legs, with a 0.5 cut for the bend radius and a 3 cut at the free corner.

That request became [this form](specs/W-009.json) and this drawing (cropped, both sheets):

![W-009: exploded view, parts list, flat patterns and information boxes](images/W-009-drawing.png)

- **Every piece is a sheet metal body**, also a flat plate, with its own flat pattern, side view, information box and laser file. The feature tree is short and says what each piece is: `FORMED RAIL 1`, `RIB 2`, `SHELF 1`. Names, quantities and descriptions are linked to the cut list, nobody types them.
- **The laser marks the assembly.** Weld lines, part names, bend marks and matching letters at the joints are etched on the face that the other parts touch. The form asks for each of them, the program does not decide.
- **Parts must fit.** Parts that run into each other are rejected, also a gusset that hits a bend radius. A part that touches nothing is rejected too.
- **Left and right are two forms.** [`mirror.py`](tools/mirror.py) makes the other hand, so each hand has its own part file and drawing.
- **The cut list is read back before anything is saved.** Every property is compared with the form, and the flat size that SOLIDWORKS writes into the cut list with the measured one.
- **A second program checks it.** [`verify_weldment.py`](tools/verify_weldment.py) plans the assembly again from the form and compares it with the model, the drawing and the laser files.

| Spec | Request | Outcome |
|---|---|---|
| W-001 | Box section, 7 plates, 2 needed | **PASS** |
| W-002 | Wall shelf, 304 stainless | **PASS** |
| W-003 | A height that was measured from a picture | **BLOCKED** until confirmed |
| W-004 | A web that starts inside the base | **REJECTED** |
| W-005 | Shelf rail, two formed rails, ribs and shelf | **PASS** |
| W-006 | Post, formed channel with a left and a right ear | **PASS** |
| W-007 | Left corner bracket | **PASS** |
| W-008 | The same bracket, right hand, made by `mirror.py` | **PASS** |
| W-009 | Formed angle with three gussets | **PASS** |

Thirty specs were run together on 30 December 2026: 20 built, 2 blocked, 8 rejected, 0 mismatches in the second check. The files of this run are not in `results/` yet.

## How it earns trust

- **Every input has a status:** confirmed, estimated, scaled or guessed. Nothing is built on a guess, or on a size measured from a picture, until an engineer approves it.
- **The AI is checked too.** If it calls a value confirmed, the script looks for that number in the request. If it is not there, the value becomes a guess.
- **The model is measured.** Size, flat size, every leg length and bend angle, thickness, radius, K-factor, and the size and position of every hole are read from the CAD model. The tolerance is 0.0001 in, or 0.01 degrees.
- **The drawing is measured.** Its dimensions are real SOLIDWORKS dimensions between model edges, and each value is compared with the form. A hole number is placed only where the calculated hole is really found.
- **The laser file is checked too.** SOLIDWORKS writes full bend lines on the cut layer. The macro replaces them with short yellow marks on an `ETCH` layer, only on bends that go up, and turns the sheet over if most bends go down. `verify_results.py` then checks the marks and that no hole is mirrored.
- **It asks whether the part can be bent.** For A36, 304 and 5052-H32 the report gives weight, cut length, die opening, the radius that air bending will really give, and tons, plus a springback range with a first angle to try. It warns when a leg is too short for the die or a hole lies over the die opening ([example](results/B-012_report.md)).
- **The checks were tested with wrong answers.** Thirty-two wrong values, one at a time, for legs, bend angles, holes, countersinks, slots, corner reliefs, weld gaps and the cut list of a welded assembly. All 32 were caught by the right check ([log A](results/TEST_026A_log.txt), [log B](results/TEST_026B_log.txt), [log C](results/TEST_026C_log.txt), [log D](results/TEST_027_log.txt), [log E](results/TEST_028_log.txt)).
- **A second program checks the first.** [`verify_results.py`](tools/verify_results.py) recalculates every size from the form and measures the DXF files itself. It found 0 mismatches.

## Set up

You need Windows, SOLIDWORKS with VBA, an English part template, and Python 3.8 or newer. No Python packages are needed.

1. In SOLIDWORKS, choose Tools > Macro > New and save it as `macro/SheetMetalSpecRunner.swp`.
2. In the VBA editor, import every file in `macro/src/` with File > Import File, then save.

## Use

Close all SOLIDWORKS documents, then double-click `MAKE_BRACKET.bat`, or run:

```
python tools/make_bracket.py "Hat bracket, 3/16 thick, ..."
```

The prompt goes to the clipboard, so it works with any AI chat and needs no API key. To skip the copy and paste, name an AI command that is installed on your computer:

```
python tools/make_bracket.py --ai "ollama run llama3.1" "Hat bracket, ..."
```

Two opposite bends in a low part? Ask first:

```
python tools/bend_room.py --thickness 0.25 --radius 0.25 --height 1.1 --die 1
```

To run all examples, type `RunAllSpecs` in the VBA Immediate window. To check the published results:

```
python tools/verify_results.py specs results/results.csv
python -m unittest discover tests
```

**Status:** every result above was run in SOLIDWORKS. On 30 December 2026 `make_bracket.py` also ran from the written request to the finished drawing on its own, 14 seconds with SOLIDWORKS open and 17 seconds with SOLIDWORKS closed. In that test the AI answer came from a file (`--answer`). A live local model has not been tested yet.

## Sources

- Screw holes: ASME B18.2.8 and B18.3.
- Tonnage and die opening: Steve Benson, The Fabricator, [The 4 pillars of press brake tonnage limits](https://www.thefabricator.com/thefabricator/article/bending/the-4-pillars-of-press-brake-tonnage-limits) and [Forming aluminum on the press brake](https://www.thefabricator.com/thefabricator/article/bending/forming-aluminum-on-the-press-brake-bending-soft-not-sharp).
- Springback: Steve Benson, The Fabricator, [Bending Basics: The hows and whys of springback and springforward](https://www.thefabricator.com/article/bending/bending-basics-the-hows-and-whys-of-springback-and-springforward).

## Limits

- Bends of 5 to 135 degrees, inch units. The older `l_bracket` type is tested at 90 degrees only.
- Next to a bend that is not 90 degrees, the leg length is measured in the model and listed in the notes, not dimensioned.
- Screws #10, 1/4 and 5/16 (ASME B18.2.8 clearance, ASME B18.3 flat heads). Edge distance and countersink depth rules are examples.
- Drawings and DXF files are made for `bent_bracket` and `tray` specs, not for the older `l_bracket` type.
- Trays: 90 degree flanges on 2 to 4 sides, holes in the base only. Flanges have no holes, and there are no hems.
- Welded assemblies: rectangular plates and 90 degree bends, no tubes or profiles, and no weld symbols. Six wrong values are tested in SOLIDWORKS, the others in Python only.
- Tolerances and material appear on the drawing only if the request gives them. The program never invents them.
- Etched marks are 3/8 in long and 3/8 in from the edge, as an example. Bends that go down get no mark. Test the DXF on scrap first: layer and colour rules differ between lasers.
- K-factors are examples. Use your own press brake data.
- The press brake numbers are air bending rules of thumb for generic dies. Published percentages for 5052 differ between sources.
- Springback is a range from published rules, not a prediction. It does not change the model. [`calibrate.py`](tools/calibrate.py) turns one measured test bend into your own K-factor and overbend angle.
- Strength, collisions with the press brake and bend order are not checked. No part has been fabricated and measured yet. An engineer must approve every part before fabrication.

## How AI was used

AI assistants (ChatGPT and Claude) wrote and reviewed much of the code under my direction, and Claude wrote the example specs. [What went wrong](docs/WHAT_WENT_WRONG.md) lists real errors from this project and how each one was caught.

## Earlier work

[`drawing-automation-v0.9/`](drawing-automation-v0.9) is the first prototype: plates, holes, drawing views and dimensions.

## License

[MIT](LICENSE). Use it, change it and share it, but keep the copyright notice.

## Author

Yunus Emre Özden, Mechanical Design and Engineering Automation

Independent portfolio project. Not affiliated with or endorsed by SOLIDWORKS.
