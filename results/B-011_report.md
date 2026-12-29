# B-011: PASS

Model and drawing match the spec

- Hole 1: 1/4 normal fit, diameter 0.281 to 0.290
- Slot 2: 1/4 normal fit, width 0.281 to 0.290, length 0.750 across the leg

| Check | Expected | Measured in CAD | Result |
|---|---|---|---|
| thickness | 0.12500 | 0.12500 | PASS |
| inside_radius | 0.12500 | 0.12500 | PASS |
| k_factor | 0.44000 | 0.44000 | PASS |
| leg_1_length | 2.00000 | 2.00000 | PASS |
| leg_2_length | 6.00000 | 6.00000 | PASS |
| leg_3_length | 2.00000 | 2.00000 | PASS |
| leg_4_length | 1.50000 | 1.50000 | PASS |
| bend_1_angle | -90.00000 | -90.00000 | PASS |
| bend_2_angle | -90.00000 | -90.00000 | PASS |
| bend_3_angle | 45.00000 | 45.00000 | PASS |
| folded_x | 3.18566 | 3.18566 | PASS |
| folded_y | 7.27405 | 7.27405 | PASS |
| folded_width | 5.00000 | 5.00000 | PASS |
| hole_1_diameter | 0.28100 | 0.28100 | PASS |
| hole_1_along | 1.50000 | 1.50000 | PASS |
| hole_1_across | 1.00000 | 1.00000 | PASS |
| hole_2_slot_width | 0.28100 | 0.28100 | PASS |
| hole_2_slot_length | 0.75000 | 0.75000 | PASS |
| hole_2_along | 1.00000 | 1.00000 | PASS |
| hole_2_across | 3.50000 | 3.50000 | PASS |
| flat_small | 0.12500 | 0.12500 | PASS |
| flat_middle | 5.00000 | 5.00000 | PASS |
| flat_large | 11.49975 | 11.49975 | PASS |
| volume | 7.17377 | 7.17377 | PASS |
| cut_length | 35.70308 | 35.70308 | PASS |
| drawing_leg_1 | 2.00000 | 2.00000 | PASS |
| drawing_leg_2 | 6.00000 | 6.00000 | PASS |
| drawing_angle_3 | 135.00000 | 135.00000 | PASS |
| drawing_width | 5.00000 | 5.00000 | PASS |
| drawing_flat_width | 5.00000 | 5.00000 | PASS |
| drawing_flat_length | 11.49975 | 11.49975 | PASS |

## Material and press brake estimate

- Cut length: 35.7 in, measured in the DXF
- Material: 5052-H32
- Weight: 0.70 lb, from the volume of the CAD model
- Die opening: 1.0 in, which gives an inside radius of about 0.120 in
- Force: about 2.1 US tons for each bend
- No warnings

| Bend | Bend angle | Springback, about | First try, bend to |
|---|---|---|---|
| 1 | 90 | 1.4 to 1.9 | 91.6 |
| 2 | 90 | 1.4 to 1.9 | 91.6 |
| 3 | 45 | 0.7 to 1.0 | 45.8 |

Air bending rules of thumb. Check them against your own tooling and press brake data.

Not checked: strength, collisions with the press brake, bend order. An engineer must approve before fabrication.
