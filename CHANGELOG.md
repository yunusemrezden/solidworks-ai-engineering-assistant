# Changelog

One entry for each upload, newest first.

## 30 December 2026, third upload

- `bend_room.py --die`: checks if the second bend of an offset still lies on the die
- 3 new lessons: read the assembly first, the die seat, ask the press brake operator before drawing. 75 Python tests

## 30 December 2026, second upload

- **One command, request to drawing.** `make_bracket.py` starts SOLIDWORKS itself, also when it is closed. Tested twice
- `bend_room.py`: stops a part with two bends too close together before SOLIDWORKS starts, and says which radius would fit
- A form with a mistake goes back to the AI with the reason, three tries at most
- `--answer` reads the AI's answer from a file, `--no-open` leaves the drawing closed
- B-014: an offset bracket without room for its bends. 73 Python tests
- 13 new lessons

## 30 December 2026

- Flat plates in welded assemblies are sheet metal bodies too, each with its own flat pattern and a side view with the thickness
- Shorter feature tree: outline, holes and cut corners in one sketch, shared sketch planes, and names such as `RIB 1` instead of `PLATE 3`
- Different thicknesses in one part: every piece keeps its own value
- The macro reads the cut list back and compares it with the form, and the flat size in the cut list with the measured one, before it saves
- `TEST_028`: six wrong values in a welded assembly
- Fixed: SOLIDWORKS refused the property `Description` of sheet metal and the macro did not notice. The parts list was right, it reads another property
- Fixed: a PDF export could wait for a click. All sheets are now chosen in the code
- W-005: the ribs touch the wall, with a corner cut for the bend radius

## 29 December 2026, second upload

- README: "What's new", welded assemblies with an example drawing, this changelog

## 29 December 2026

- **Welded assemblies** of flat plates and plates with 90 degree bends: separate bodies, cut list, parts list, balloons, exploded view, linked information boxes, one laser file for each piece
- Etched weld lines, part names, bend marks and matching letters at the joints, each one a question in the form
- Bent pieces with their own flat pattern, bend lines and a folded view
- Gussets with cut corners that fit around a bend radius
- `mirror.py`: the form of the other hand
- New status `scaled` for a size that was measured from a picture. It blocks the build
- `verify_weldment.py`, `hole_chain.py`, `bend_table.py`, `revision.py`, `formed_bend.py`
- `LESSONS_FROM_REAL_WORK.md` and `PROJECT_STATUS.md`
- 9 new specs, 30 in total. 65 Python tests

## 28 December 2026

- 22:11 Trays with obround corner relief and weld gap, tolerances, title block
- 21:46 MIT license
- 21:44 Springback range, information box on the drawing, test bend calibration, sources
- 21:33 Material, weight, cut length and press brake estimate. Countersink circles removed from the laser file
- 21:12 Etched marks for bends that go up, bend lines removed from the cut layer, check for mirrored holes
- 20:40 Bends from 5 to 135 degrees, measured legs and angles, parts that cross themselves are rejected
- 20:14 Slots, flat pattern DXF, automatic drawing, one-command workflow
- 19:47 Wrong value test for bent brackets: ten wrong values, all caught
- 18:57 Native example files removed, STEP, PDF and DXF kept
- 18:29 Bent brackets with screw holes and countersinks
- 12:26 L brackets from a form, with measured checks

## 21 December 2026

- First version, v0.9: plate, holes, drawing views and dimensions. Now in `drawing-automation-v0.9/`
