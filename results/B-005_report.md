# B-005: PASS

Model and drawing match the spec

- Slot 1: 1/4 normal fit, width 0.281 to 0.290, length 0.750 along the leg
- Slot 2: 1/4 normal fit, width 0.281 to 0.290, length 0.750 along the leg
- Slot 3: 1/4 normal fit, width 0.281 to 0.290, length 1.000 across the leg

| Check | Expected | Measured in CAD | Result |
|---|---|---|---|
| thickness | 0.12500 | 0.12500 | PASS |
| inside_radius | 0.12500 | 0.12500 | PASS |
| k_factor | 0.44000 | 0.44000 | PASS |
| leg_1_length | 2.50000 | 2.50000 | PASS |
| leg_2_length | 2.00000 | 2.00000 | PASS |
| leg_3_length | 2.50000 | 2.50000 | PASS |
| bend_1_angle | 90.00000 | 90.00000 | PASS |
| bend_2_angle | -90.00000 | -90.00000 | PASS |
| folded_x | 5.00000 | 5.00000 | PASS |
| folded_y | 2.12500 | 2.12500 | PASS |
| folded_width | 4.00000 | 4.00000 | PASS |
| hole_1_slot_width | 0.28100 | 0.28100 | PASS |
| hole_1_slot_length | 0.75000 | 0.75000 | PASS |
| hole_1_along | 1.25000 | 1.25000 | PASS |
| hole_1_across | 1.00000 | 1.00000 | PASS |
| hole_2_slot_width | 0.28100 | 0.28100 | PASS |
| hole_2_slot_length | 0.75000 | 0.75000 | PASS |
| hole_2_along | 1.25000 | 1.25000 | PASS |
| hole_2_across | 3.00000 | 3.00000 | PASS |
| hole_3_slot_width | 0.28100 | 0.28100 | PASS |
| hole_3_slot_length | 1.00000 | 1.00000 | PASS |
| hole_3_along | 1.40000 | 1.40000 | PASS |
| hole_3_across | 2.00000 | 2.00000 | PASS |
| flat_small | 0.12500 | 0.12500 | PASS |
| flat_middle | 4.00000 | 4.00000 | PASS |
| flat_large | 6.81549 | 6.81549 | PASS |
| volume | 3.33807 | 3.33807 | PASS |
| cut_length | 27.59334 | 27.59334 | PASS |
| drawing_leg_1 | 2.50000 | 2.50000 | PASS |
| drawing_leg_2 | 2.00000 | 2.00000 | PASS |
| drawing_leg_3 | 2.50000 | 2.50000 | PASS |
| drawing_width | 4.00000 | 4.00000 | PASS |
| drawing_flat_width | 4.00000 | 4.00000 | PASS |
| drawing_flat_length | 6.81549 | 6.81549 | PASS |

## Material and press brake estimate

- Cut length: 27.6 in, measured in the DXF
- Material not specified: no weight and no press brake estimate

Not checked: strength, collisions with the press brake, bend order, springback. An engineer must approve before fabrication.
