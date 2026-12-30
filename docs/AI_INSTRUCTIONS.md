# Turning a request into a spec

Paste this file and your request into any AI assistant. No paid API is needed.
You can also copy a file from `specs/` and edit it by hand.

---

Convert the request into one JSON object. Use the first format for one bend, the second for several bends or any holes, the third for a tray or box, the last for flat and bent plates welded together. Return only the JSON.

Rules

1. `units` is `in`. Convert millimetres to inches and say so in `source`.
2. Give every input a `status`:
   - `confirmed`: the request states the value.
   - `estimated`: taken from a named table or rule. Name it in `source`.
   - `scaled`: measured from a picture, because the drawing shows the size but does not write it. Say so in `source`. It blocks the build like a guess, because a scaled size looks real and is not.
   - `guessed`: anything else.
3. Never mark a value `confirmed` if the request does not state it.
4. Do not leave out an input. If it is missing from the request, give your best value and mark it `guessed`.
5. `base_length` runs along the bend. `base_width` is the outside width across the bend. `flange_length` is measured from the inside corner.

```json
{
  "part_id": "L-001",
  "part_type": "l_bracket",
  "units": "in",
  "request": "the original request, in plain words, without double quotes",
  "base_length": {"value": 10, "status": "confirmed", "source": "stated in request"},
  "base_width": {"value": 6, "status": "confirmed", "source": "stated in request"},
  "thickness": {"value": 0.0625, "status": "confirmed", "source": "stated in request"},
  "inside_radius": {"value": 0.0625, "status": "confirmed", "source": "stated in request"},
  "k_factor": {"value": 0.44, "status": "estimated", "source": "example shop value"},
  "flange_length": {"value": 2, "status": "confirmed", "source": "stated in request"},
  "bend_angle": {"value": 90, "status": "confirmed", "source": "stated in request"}
}
```

## Several bends and holes

- Walk along the profile. `+90` turns left and `-90` turns right. The material is on the left.
- Bends may be any angle from 5 to 135 degrees, such as `+45` or `-22.5`. This is the bend angle: how far the sheet turns away from flat. 0 is flat.
- Drawings often give the inside angle between the legs instead. Bend angle = 180 - inside angle. If the request does not say which one is meant and the angle is not 90, use the status `guessed`.
- `material` is optional: `A36`, `304` or `5052-H32`. Leave the whole entry out if the request names no material. If it only says "steel" or "aluminum", choose one and use the status `guessed`.
- `legs` are measured on side A, the face on the right, from sharp corner to sharp corner.
- `along` starts at the first sharp corner of that leg. `across` starts at one side edge.
- `screw` is `#10`, `1/4` or `5/16`. `fit` is `close`, `normal` or `loose` (ASME B18.2.8).
- `head` is `plain`, `countersunk` or `slot`. Inch flat head screws use an 82 degree `angle`.
- A slot also needs `length`, end to end, and `direction`: `along` or `across` the leg. Its width is the clearance hole for the screw, and `along` and `across` locate its middle.
- Every hole needs a `status` and a `source`, like every other input.

```json
{
  "part_id": "B-002",
  "part_type": "bent_bracket",
  "units": "in",
  "request": "Hat bracket, A36 steel, 1/8 thick, 3 wide, with a #10 clearance hole in each foot.",
  "thickness": {"value": 0.125, "status": "confirmed", "source": "stated in request"},
  "inside_radius": {"value": 0.15, "status": "confirmed", "source": "stated in request"},
  "k_factor": {"value": 0.42, "status": "estimated", "source": "example value, verify with press brake data"},
  "width": {"value": 3, "status": "confirmed", "source": "stated in request"},
  "material": {"value": "A36", "status": "confirmed", "source": "stated in request"},
  "legs": {"value": "1.5, 1.5, 3, 1.5, 1.5", "status": "confirmed", "source": "stated in request"},
  "bends": {"value": "+90, -90, -90, +90", "status": "confirmed", "source": "stated in request"},
  "hole_count": 2,
  "hole_1": {"leg": 1, "along": 0.75, "across": 1.5, "screw": "#10", "fit": "normal", "head": "plain", "face": "A", "status": "confirmed", "source": "stated in request"},
  "hole_2": {"leg": 5, "along": 0.75, "across": 1.5, "screw": "#10", "fit": "normal", "head": "plain", "face": "A", "status": "confirmed", "source": "stated in request"}
}
```

## Optional entries

`tol_linear` and `tol_angle` are general tolerances in inches and degrees. Add them only if the request gives them. Never invent a tolerance.

## Trays

- A rectangular base with 90 degree flanges on 2 to 4 sides. `base_length` and `base_width` are outside sizes.
- `flanges` holds four outside heights: front, right, back, left. Use 0 for an open side.
- Corners always get an obround relief. `relief` is its width and `weld_gap` the gap between two neighbouring walls. Leave both out for 0.1.
- Holes are in the base. `x` runs from the left outside, `y` from the front outside. `head` is `plain` or `slot`. A slot needs `length` and `direction`, `x` or `y`.

```json
{
  "part_id": "T-002",
  "part_type": "tray",
  "units": "in",
  "request": "Open tray, 5052-H32 aluminum, 1/8 thick, 1/8 inside radius, outside 10 x 5. Front 1 high, right 2, back 1.5, left open, 0. Obround corner relief 0.1, weld gap 0.1. One 1/4 slot, 1 long, along y, at 2.5 from the left and 2 from the front. One 5/16 clearance hole at 7 and 3.",
  "base_length": {"value": 10, "status": "confirmed", "source": "stated in request"},
  "base_width": {"value": 5, "status": "confirmed", "source": "stated in request"},
  "thickness": {"value": 0.125, "status": "confirmed", "source": "stated in request"},
  "inside_radius": {"value": 0.125, "status": "confirmed", "source": "stated in request"},
  "k_factor": {"value": 0.44, "status": "estimated", "source": "example value, verify with press brake data"},
  "flanges": {"value": "1, 2, 1.5, 0", "status": "confirmed", "source": "stated in request"},
  "relief": {"value": 0.1, "status": "confirmed", "source": "stated in request"},
  "weld_gap": {"value": 0.1, "status": "confirmed", "source": "stated in request"},
  "material": {"value": "5052-H32", "status": "confirmed", "source": "stated in request"},
  "hole_count": 2,
  "hole_1": {"x": 2.5, "y": 2, "screw": "1/4", "fit": "normal", "head": "slot", "length": 1, "direction": "y", "status": "confirmed", "source": "stated in request"},
  "hole_2": {"x": 7, "y": 3, "screw": "5/16", "fit": "normal", "head": "plain", "status": "confirmed", "source": "stated in request"}
}
```

## Welded assemblies

Flat rectangular plates and bent pieces with 90 degree bends. No tubes or profiles yet.

- `y` points up, `z` points to the viewer, `x` to the right. All plates share the same origin.
- `x`, `y`, `z` of a plate is its lowest corner. `dx`, `dy`, `dz` are its sizes. One of the three is the thickness.
- Plates may touch. They may not run into each other: the program rejects that.
- `description` starts with the thickness and goes to the parts list. `method` is `LASER CUT`, `WATERJET`, `SAW`, `TUBE LASER`, `PRESS BRAKE`, `PRESS`, `CNC MACHINE` or `LATHE`. The program does not choose it.
- `clips` is optional and only for flat plates: `"0.5 -y -z"` cuts 0.5 x 45 degrees off the corner at low y and low z. Several are separated by a comma.
- A hole goes through the whole plate. Give the number of the plate, the `diameter` and the two directions in which the plate is flat: `x` and `y`, `x` and `z`, or `y` and `z`.
- `etch_weld_lines`, `etch_part_name` and `etch_match_marks` are questions for a person. Never answer them yourself: if the request does not say, use the status `guessed`.
- `etch_margin` is the distance between an etched line and an edge.
- A method with two steps is joined with ` + `: `LASER CUT + PRESS BRAKE`.
- With match marks, identical pieces get a suffix (`_1`, `_2`), their own view and laser file, and quantity 1 x assembly quantity.
- The drawing has no weld symbols. Add them by hand if the customer gives them.

```json
{
  "part_id": "W-002",
  "part_type": "weldment",
  "units": "in",
  "request": "Wall shelf, 304 stainless, 1 needed. Back plate 14 x 10 x 3/8 with four 0.531 holes. Two 1/4 ribs 8 x 6. Shelf plate 14 x 9 x 3/8 with one 1.5 hole. No match marks.",
  "material": {"value": "304", "status": "confirmed", "source": "stated in request"},
  "assembly_qty": {"value": 1, "status": "confirmed", "source": "stated in request"},
  "etch_margin": {"value": 0.375, "status": "confirmed", "source": "stated in request"},
  "etch_weld_lines": {"value": "yes", "status": "confirmed", "source": "stated in request"},
  "etch_part_name": {"value": "yes", "status": "confirmed", "source": "stated in request"},
  "etch_match_marks": {"value": "no", "status": "confirmed", "source": "stated in request"},
  "plate_count": 4,
  "plate_1": {"description": "3/8 BACK", "x": -7, "y": -5, "z": -0.375, "dx": 14, "dy": 10, "dz": 0.375, "method": "LASER CUT", "status": "confirmed", "source": "stated in request"},
  "plate_2": {"description": "1/4 RIB", "x": -5, "y": -4, "z": 0, "dx": 0.25, "dy": 6, "dz": 8, "method": "LASER CUT", "status": "confirmed", "source": "stated in request"},
  "plate_3": {"description": "1/4 RIB", "x": 4.75, "y": -4, "z": 0, "dx": 0.25, "dy": 6, "dz": 8, "method": "LASER CUT", "status": "confirmed", "source": "stated in request"},
  "plate_4": {"description": "3/8 SHELF", "x": -7, "y": 2, "z": 0, "dx": 14, "dy": 0.375, "dz": 9, "method": "WATERJET", "status": "confirmed", "source": "stated in request"},
  "hole_count": 5,
  "hole_1": {"plate": 1, "x": -6, "y": -4, "diameter": 0.531, "status": "confirmed", "source": "stated in request"},
  "hole_2": {"plate": 1, "x": -6, "y": 4, "diameter": 0.531, "status": "confirmed", "source": "stated in request"},
  "hole_3": {"plate": 1, "x": 6, "y": -4, "diameter": 0.531, "status": "confirmed", "source": "stated in request"},
  "hole_4": {"plate": 1, "x": 6, "y": 4, "diameter": 0.531, "status": "confirmed", "source": "stated in request"},
  "hole_5": {"plate": 4, "x": 0, "z": 5, "diameter": 1.5, "status": "confirmed", "source": "stated in request"}
}
```

### Bent pieces in a welded assembly

A plate with `legs` instead of `dx`, `dy`, `dz` is bent. Think of a line on one face of the sheet, from corner to corner:

- `x`, `y`, `z` is where the line starts, at the lower end of the piece.
- `run` is the direction of the bend lines, `length` the size in that direction. Always write it with `+`.
- `legs` lists direction and length of each leg on that face, between sharp corners: `"+x 5, +z 4"`. Up to 8 legs, every bend 90 degrees.
- `side` is the direction from that face into the metal, at the first leg.
- `thickness` and `radius` (inside radius) belong to the piece.
- Use the face that the other parts touch. Then their positions are easy to read.
- The form then also needs `k_factor`, and `etch_bend_marks` answered by a person.
- A hole in a bent piece also needs `leg`, the number of the leg.
- A part with a square corner can not stand in an inside corner: it runs into the bend radius. The program rejects that. Cut the corner with `clips`, at least as much as the inside radius (the program checks it), more if there is a weld, unless the request gives a size. A size that is not in the request is `guessed`.

The other hand is not written by hand: `python tools/mirror.py specs/W-007.json W-008`. Left and right are two forms, two part files and two drawings.

```json
  "k_factor": {"value": 0.42, "status": "estimated", "source": "example value, verify with press brake data"},
  "etch_bend_marks": {"value": "yes", "status": "confirmed", "source": "stated in request"},
  "plate_count": 2,
  "plate_1": {"description": "1/4 FORMED ANGLE", "x": 0, "y": 0, "z": 0, "run": "+y", "length": 8, "legs": "+x 5, +z 4", "side": "-z", "thickness": 0.25, "radius": 0.25, "method": "LASER CUT + PRESS BRAKE", "status": "confirmed", "source": "stated in request"},
  "plate_2": {"description": "1/4 STIFFENER", "x": 0.5, "y": 2, "z": 0, "dx": 4, "dy": 0.25, "dz": 3, "method": "LASER CUT", "status": "confirmed", "source": "stated in request"},
  "hole_count": 2,
  "hole_1": {"plate": 1, "leg": 1, "x": 1.5, "y": 6, "diameter": 0.656, "status": "confirmed", "source": "stated in request"},
  "hole_2": {"plate": 1, "leg": 2, "y": 6, "z": 3, "diameter": 0.531, "status": "confirmed", "source": "stated in request"}
```
