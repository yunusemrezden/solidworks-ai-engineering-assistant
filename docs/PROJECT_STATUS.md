# Project status

Read this first in every new chat. Update it at the end of every work session, and show the owner what changed.
No customer, job, part number, drawing or file path of a real job belongs in this file.
Every upload to GitHub also gets an entry in `CHANGELOG.md`. PDF files made by SOLIDWORKS store the user name of the computer as author: empty it before an upload.

**Last update:** 30 December 2026

## What the project does

A written request becomes a form (JSON). An engineer approves it. A VBA macro builds the sheet metal part in SOLIDWORKS, measures the finished model, compares it with the form, and makes the flat pattern DXF, the STEP file and the drawing.

## Where it stands

| Item | State |
|---|---|
| Public code | GitHub `main`, 30 December 2026: code, tests, forms and notes are the same as on the computer. The macro file (`.swp`) stays on the computer |
| Part types | L bracket, bent bracket (5 to 135 degrees, holes, countersinks, slots), tray (2 to 4 flanges, corner relief, base holes), welded assembly of flat and bent plates (90 degree bends), every plate a sheet metal body with its own flat pattern |
| Example specs | 31. Last full run 30 December 2026, 09:11, with 30 of them: 20 built, 2 blocked and 8 rejected, as intended. B-014 was run alone at 10:36 and rejected, as intended |
| One command | Works, 30 December 2026. `make_bracket.py` started SOLIDWORKS itself, built the part and made the drawing: 14 s with SOLIDWORKS open, 17 s from closed. The AI answer came from a file and the approval was typed in advance |
| Independent check | `verify_results.py`: 0 mismatches on that run |
| Python tests | 75 of 75 pass, 30 December 2026. 73 of them also ran on Windows, before the die check was added |
| Wrong value tests | 32 of 32 caught, 30 December 2026, with the final macro. Six of them in a welded assembly (`TEST_028`) |
| License | MIT |

## Not proven yet

- One command with a live AI has not been tested: no local model has filled in a form yet, and the retry after a wrong form was only tested in Python.
- `bend_room.py` is geometry only, also its die check. No press brake operator has confirmed its limit (straight metal of 2 x thickness between two bends).
- No part has been cut, bent and measured.
- Welded assemblies: only 90 degree bends, no tube or profile. No welded assembly has been made and measured.
- A flat pattern that really fails has not been tested. The check for a zero flat size exists, but no test part produced one.
- SOLIDWORKS stopped answering after tests on 29 and 30 December. The cause is not proven. It did not come back in the last runs.
- K-factors and press brake numbers are examples, not shop data.

## Not on GitHub yet

- Drawings, reports and laser files of the specs W-001 to W-009. `results/` still holds the run of 28 December with 21 specs, plus the logs of the wrong value tests

## State of the candidates, 29 December 2026

| Candidate | State |
|---|---|
| 1 `scaled` status | Done. It blocks the build, spec W-003 proves it |
| 2 Check in every configuration | Not needed for the hands: `mirror.py` makes a form of its own for the other hand |
| 3 Hole positions | Done as a separate tool, `hole_chain.py`: dimension chain against the total and against a DXF |
| 4 Typed quantities | Done for welded assemblies: quantities are linked and compared with the form |
| 5 Information box | First version done for welded assemblies. The cut list links work |
| 6 Revision box | Only the text proposal and its check, `revision.py`. No clouds, no row on the drawing |
| 7 Bend settings | Table tool done, `bend_table.py`. Not connected to the macro, the table has no shop data |
| 8 Etched lines | Done for welded assemblies: weld lines, part name, match marks, bend marks as a question |

Next open steps: a local model that fills in the form, a photo or PDF as input, tubes and profiles with a cut length list, the bend table connected to the macro. The first real row of the bend table waits for a measured sample.

## Candidates

1. A `scaled` status, so that a size measured from a picture can never pass as `confirmed`.
2. A check that runs in every configuration.
3. A comparison of all hole positions between a drawing and the model.
4. A comparison of typed quantities with the cut list.
5. A linked information box for multibody parts. The note reads the model, nobody types the values:
   - Drawing: `$PRP:"..."`. Model: `$PRPMODEL:"..."`. Cut list item: `$PRPWLD:"..."`, only when the note belongs to the view of that body. The cut list links are tested and work.
   - Profile is the sheet metal thickness for sheet metal and the description for structural profiles, and it must match the measured thickness. An assembly with mixed thicknesses shows VARIOUS.
   - The box goes on the flat pattern view at 1:1. A sheet metal part without a flat pattern view is an error.
   - A note cannot multiply. The macro calculates the total (part quantity x assembly quantity), writes it to a property, and the note links to it.
   - An etched part name on the flat pattern, equal to the cut list name and to the box. The check compares the three, and also that the text is on the etch layer, inside the outline, readable and not mirrored.
6. A revision box. Each change adds one row: number, by, approved, date, description.
   - The macro compares the new model with the last released one and proposes the description from what really changed. An engineer edits and approves it. The macro never fills in the approval.
   - Each changed dimension gets a revision cloud and the number of the revision.
   - The check fails if a dimension changed and no revision row mentions it.
7. Adjustable bend settings. Every shop has its own machines and worn tooling, so the values belong in a settings file and not in the code.
   - One row for each combination of material, thickness, inside radius, method (air bend, bottomed, formed with a large radius) and die. Each row holds the K-factor, the overbend angle, the date and where the value comes from.
   - Two separate values: the K-factor changes the flat length, springback changes the angle and is corrected by overbending. One must not be used to repair the other.
   - Each bend can point to its own row, because one part can have a sharp bend and a formed radius. Today a part has one K-factor and one radius.
   - The program warns when no row matches or when a row is old. `calibrate.py` already turns a test bend into a K-factor and an overbend angle, and should write the row.
   - Bend values may be public. The name of the shop may not.
   - First step done: `tools/formed_bend.py` calculates the tool radius and the overbend angle for a large formed radius, from the material or from one test piece. Checked by calculation only, not on a real part. Not connected to the macro. Not for bump bending.
8. Etched lines, when the program supports multibody parts. The form asks first, the program never decides alone:
   - `etch_weld_lines`: yes or no. Show where the other parts sit.
   - `etch_bend_marks`: yes or no. Suggest no for simple bends and yes for complex ones, for example many bends, unequal angles or parts that are easy to turn over. The person decides. Today the program always etches marks on UP bends, without asking.
   - `etch_part_name`: yes or no. The name is the one in the cut list.
   - `etch_match_marks`: yes or no. The same letters on both sides of each joint, AA, BB, CC, then AB, AC. The item number and quantity in the parts list stay the same. Each piece gets a suffix (`_1`, `_2`, `_3`), its own flat pattern, laser file and information box, and quantity 1 x assembly quantity.
   - Check: the pieces of one item add up to its quantity in the parts list. Otherwise 3 pieces with quantity 3 would become 9 parts.
   - Colors are settings: one for the PDF (magenta) and one for the laser file (yellow). The program checks both files.
   - A question without an answer blocks the build, like every other missing input.
   - Weld lines: on the face that the other part touches, taken from the edges of that part (Convert Entities), as the last sketches before the flat pattern. Steel: across the whole part, stop 3/8 in before each edge. Aluminum: no long lines across the part.
   - Checks: the etched face is the right one (inside: bends read UP, outside: DOWN), every line lies under a real part, no line on a bend or closer than 3/8 in to an edge, all lines on the `ETCH` layer and none on the cut layer.

## Log

| Date | What was added | Checked by |
|---|---|---|
| 30 Dec 2026 | First run from a written request to the drawing without touching the screen. SOLIDWORKS stays open afterwards | Two runs in CAD, `verify_results.py` 0 mismatches |
| 30 Dec 2026 | `bend_room.py`: two bends too close together, with the largest radius that fits. Spec B-014 | 6 Python tests, hand calculation, rejected by the macro too |
| 30 Dec 2026 | `bend_room.py --die`: does the second bend still lie on the die? Three more lessons: assembly first, die seat, ask the operator before drawing | 2 Python tests, hand calculation. Not proven on a press brake |
| 30 Dec 2026 | A wrong form goes back to the AI with the reason, three tries at most. Sizes that do not work go to the engineer, not to the AI | 2 Python tests |
| 30 Dec 2026 | 13 lessons from a job with three bent parts | Waiting for the owner |
| 30 Dec 2026 | Flat plates as sheet metal, shared planes, clear names, own thickness for each piece, side view of every piece | 30 spec run, `verify_results.py`, every welded sheet seen by eye |
| 30 Dec 2026 | Cut list read back, flat size check, PDF without a window, `TEST_028` | 32 of 32 wrong values caught |
| 29 Dec 2026 | Cut corners for gussets: they fit around the bend radius, and the etched lines get shorter with them | W-009 in CAD, 2 Python tests |
| 29 Dec 2026 | Bent pieces in welded assemblies: real sheet metal bodies, one flat pattern configuration each, bend lines, folded view, bend marks. Every piece at its own scale | 30 spec run, `verify_results.py`, flat length by hand |
| 29 Dec 2026 | `mirror.py`: the form of the other hand | 4 Python tests, W-007 and W-008 built in CAD |
| 29 Dec 2026 | Welded assemblies: separate bodies, cut list, parts list, balloons, linked information boxes, etched lines, exploded view, one DXF for each piece | 25 spec run, `verify_results.py` |
| 29 Dec 2026 | `scaled` status blocks the build | Spec W-003, Python tests |
| 29 Dec 2026 | `hole_chain.py`, `bend_table.py`, `revision.py` | Python tests only |
| 29 Dec 2026 | Seven lessons, welded assembly format in `AI_INSTRUCTIONS.md` | Waiting for the owner |
| 29 Dec 2026 | Quantity rule for pieces with match marks, candidate 8. No code | Owner informed in chat |
| 29 Dec 2026 | Match marks and etch colors added to candidate 8, two lessons. No code | Owner informed in chat |
| 29 Dec 2026 | Candidate 8: etched lines as a question in the form. Plan only, no code | Owner informed in chat |
| 29 Dec 2026 | Four lessons about etched lines | Owner informed in chat |
| 29 Dec 2026 | Etched part name check added to candidate 5. Plan only, no code | Owner informed in chat |
| 29 Dec 2026 | `tools/formed_bend.py` and its 7 tests | 7 of 7 tests pass, no real part yet |
| 29 Dec 2026 | Candidate 7: adjustable bend settings. Plan only, no code. Owner allows public bend values | Owner informed in chat |
| 29 Dec 2026 | Candidate 6: revision box. Plan only, no code | Owner informed in chat |
| 29 Dec 2026 | Candidate 5: linked information box. Plan only, no code | Owner informed in chat |
| 29 Dec 2026 | Lessons file and status file. No code change | Owner informed in chat |
| 28 Dec 2026 | Trays, tolerances, title block | 21 spec run, `verify_results.py` |
| 28 Dec 2026 | Springback range, information box, test bend calibration, MIT license | Spec run |
| 28 Dec 2026 | Material, weight, cut length, press brake estimate | Spec run |
| 28 Dec 2026 | Etched bend marks, mirrored hole check | Spec run |
| 28 Dec 2026 | Bends from 5 to 135 degrees | Spec run, wrong value tests |
| 28 Dec 2026 | Slots, flat DXF, automatic drawing, one command workflow | Spec run |
| 28 Dec 2026 | Bent brackets, screw holes, countersinks | Spec run, wrong value tests |
| 21 Dec 2026 | First prototype | - |
