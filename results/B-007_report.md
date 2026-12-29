# B-007: PASS

Model and drawing match the spec

- Slot 1: 1/4 normal fit, width 0.281 to 0.290, length 1.000 across the leg
- Slot 2: 1/4 normal fit, width 0.281 to 0.290, length 1.000 across the leg
- Hole 3: 1/4 normal fit, diameter 0.281 to 0.290, countersink 0.531 x 82 deg on side B
- Hole 4: 1/4 normal fit, diameter 0.281 to 0.290, countersink 0.531 x 82 deg on side B
- Hole 5: 5/16 normal fit, diameter 0.344 to 0.354

| Check | Expected | Measured in CAD | Result |
|---|---|---|---|
| thickness | 0.18750 | 0.18750 | PASS |
| inside_radius | 0.18750 | 0.18750 | PASS |
| k_factor | 0.44000 | 0.44000 | PASS |
| leg_1_length | 2.50000 | 2.50000 | PASS |
| leg_2_length | 2.50000 | 2.50000 | PASS |
| leg_3_length | 5.00000 | 5.00000 | PASS |
| leg_4_length | 2.50000 | 2.50000 | PASS |
| leg_5_length | 2.50000 | 2.50000 | PASS |
| bend_1_angle | 90.00000 | 90.00000 | PASS |
| bend_2_angle | -90.00000 | -90.00000 | PASS |
| bend_3_angle | -90.00000 | -90.00000 | PASS |
| bend_4_angle | 90.00000 | 90.00000 | PASS |
| folded_x | 10.00000 | 10.00000 | PASS |
| folded_y | 2.68750 | 2.68750 | PASS |
| folded_width | 4.00000 | 4.00000 | PASS |
| hole_1_slot_width | 0.28100 | 0.28100 | PASS |
| hole_1_slot_length | 1.00000 | 1.00000 | PASS |
| hole_1_along | 1.00000 | 1.00000 | PASS |
| hole_1_across | 2.00000 | 2.00000 | PASS |
| hole_2_slot_width | 0.28100 | 0.28100 | PASS |
| hole_2_slot_length | 1.00000 | 1.00000 | PASS |
| hole_2_along | 1.50000 | 1.50000 | PASS |
| hole_2_across | 2.00000 | 2.00000 | PASS |
| hole_3_diameter | 0.28100 | 0.28100 | PASS |
| hole_3_along | 1.25000 | 1.25000 | PASS |
| hole_3_across | 2.00000 | 2.00000 | PASS |
| hole_3_sink_diameter | 0.53100 | 0.53100 | PASS |
| hole_3_sink_angle | 82.00000 | 82.00000 | PASS |
| hole_4_diameter | 0.28100 | 0.28100 | PASS |
| hole_4_along | 3.75000 | 3.75000 | PASS |
| hole_4_across | 2.00000 | 2.00000 | PASS |
| hole_4_sink_diameter | 0.53100 | 0.53100 | PASS |
| hole_4_sink_angle | 82.00000 | 82.00000 | PASS |
| hole_5_diameter | 0.34400 | 0.34400 | PASS |
| hole_5_along | 2.50000 | 2.50000 | PASS |
| hole_5_across | 2.00000 | 2.00000 | PASS |
| flat_small | 0.18750 | 0.18750 | PASS |
| flat_middle | 4.00000 | 4.00000 | PASS |
| flat_large | 14.44646 | 14.44646 | PASS |
| volume | 10.72758 | 10.72758 | PASS |
| cut_length | 44.38078 | 44.38078 | PASS |
| drawing_leg_1 | 2.50000 | 2.50000 | PASS |
| drawing_leg_2 | 2.50000 | 2.50000 | PASS |
| drawing_leg_3 | 5.00000 | 5.00000 | PASS |
| drawing_leg_4 | 2.50000 | 2.50000 | PASS |
| drawing_leg_5 | 2.50000 | 2.50000 | PASS |
| drawing_width | 4.00000 | 4.00000 | PASS |
| drawing_flat_width | 4.00000 | 4.00000 | PASS |
| drawing_flat_length | 14.44646 | 14.44646 | PASS |

## Material and press brake estimate

- Cut length: 44.4 in, measured in the DXF
- Material: A36
- Weight: 3.05 lb, from the volume of the CAD model
- Die opening: 1.25 in, which gives an inside radius of about 0.200 in
- Force: about 5.4 US tons for each bend
- No warnings

| Bend | Bend angle | Springback, about | First try, bend to |
|---|---|---|---|
| 1 | 90 | 0.5 to 1.1 | 90.8 |
| 2 | 90 | 0.5 to 1.1 | 90.8 |
| 3 | 90 | 0.5 to 1.1 | 90.8 |
| 4 | 90 | 0.5 to 1.1 | 90.8 |

Air bending rules of thumb. Check them against your own tooling and press brake data.

Not checked: strength, collisions with the press brake, bend order. An engineer must approve before fabrication.
