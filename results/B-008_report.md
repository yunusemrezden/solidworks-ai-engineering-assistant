# B-008: PASS

Model and drawing match the spec

- Slot 1: 1/4 normal fit, width 0.281 to 0.290, length 1.000 across the leg
- Hole 2: 5/16 normal fit, diameter 0.344 to 0.354
- Hole 3: 1/4 normal fit, diameter 0.281 to 0.290, countersink 0.531 x 82 deg on side B
- Hole 4: 1/4 normal fit, diameter 0.281 to 0.290, countersink 0.531 x 82 deg on side B

| Check | Expected | Measured in CAD | Result |
|---|---|---|---|
| thickness | 0.18750 | 0.18750 | PASS |
| inside_radius | 0.18750 | 0.18750 | PASS |
| k_factor | 0.44000 | 0.44000 | PASS |
| leg_1_length | 2.50000 | 2.50000 | PASS |
| leg_2_length | 3.00000 | 3.00000 | PASS |
| leg_3_length | 4.00000 | 4.00000 | PASS |
| leg_4_length | 2.50000 | 2.50000 | PASS |
| bend_1_angle | 45.00000 | 45.00000 | PASS |
| bend_2_angle | -45.00000 | -45.00000 | PASS |
| bend_3_angle | 60.00000 | 60.00000 | PASS |
| folded_x | 9.87132 | 9.87132 | PASS |
| folded_y | 4.38013 | 4.38013 | PASS |
| folded_width | 4.00000 | 4.00000 | PASS |
| hole_1_slot_width | 0.28100 | 0.28100 | PASS |
| hole_1_slot_length | 1.00000 | 1.00000 | PASS |
| hole_1_along | 1.00000 | 1.00000 | PASS |
| hole_1_across | 2.00000 | 2.00000 | PASS |
| hole_2_diameter | 0.34400 | 0.34400 | PASS |
| hole_2_along | 1.50000 | 1.50000 | PASS |
| hole_2_across | 2.00000 | 2.00000 | PASS |
| hole_3_diameter | 0.28100 | 0.28100 | PASS |
| hole_3_along | 1.75000 | 1.75000 | PASS |
| hole_3_across | 1.00000 | 1.00000 | PASS |
| hole_3_sink_diameter | 0.53100 | 0.53100 | PASS |
| hole_3_sink_angle | 82.00000 | 82.00000 | PASS |
| hole_4_diameter | 0.28100 | 0.28100 | PASS |
| hole_4_along | 1.75000 | 1.75000 | PASS |
| hole_4_across | 3.00000 | 3.00000 | PASS |
| hole_4_sink_diameter | 0.53100 | 0.53100 | PASS |
| hole_4_sink_angle | 82.00000 | 82.00000 | PASS |
| flat_small | 0.18750 | 0.18750 | PASS |
| flat_middle | 4.00000 | 4.00000 | PASS |
| flat_large | 11.80786 | 11.80786 | PASS |
| volume | 8.76721 | 8.76721 | PASS |
| cut_length | 36.78278 | 36.78278 | PASS |
| drawing_angle_1 | 135.00000 | 135.00000 | PASS |
| drawing_angle_2 | 135.00000 | 135.00000 | PASS |
| drawing_angle_3 | 120.00000 | 120.00000 | PASS |
| drawing_width | 4.00000 | 4.00000 | PASS |
| drawing_flat_width | 4.00000 | 4.00000 | PASS |
| drawing_flat_length | 11.80786 | 11.80786 | PASS |

## Material and press brake estimate

- Cut length: 36.8 in, measured in the DXF
- Material: A36
- Weight: 2.49 lb, from the volume of the CAD model
- Die opening: 1.25 in, which gives an inside radius of about 0.200 in
- Force: about 5.4 US tons for each bend
- No warnings

| Bend | Bend angle | Springback, about | First try, bend to |
|---|---|---|---|
| 1 | 45 | 0.3 to 0.5 | 45.4 |
| 2 | 45 | 0.3 to 0.5 | 45.4 |
| 3 | 60 | 0.3 to 0.7 | 60.5 |

Air bending rules of thumb. Check them against your own tooling and press brake data.

Not checked: strength, collisions with the press brake, bend order. An engineer must approve before fabrication.
