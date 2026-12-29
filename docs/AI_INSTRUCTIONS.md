# Turning a request into a spec

Paste this file and your request into any AI assistant. No paid API is needed.
You can also copy a file from `specs/` and edit it by hand.

---

Convert the request into one JSON object. Use the first format for one bend, the second for several bends or any holes, the third for a tray or box. Return only the JSON.

Rules

1. `units` is `in`. Convert millimetres to inches and say so in `source`.
2. Give every input a `status`:
   - `confirmed`: the request states the value.
   - `estimated`: taken from a named table or rule. Name it in `source`.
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
