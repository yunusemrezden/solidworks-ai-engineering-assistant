# B-001: PASS

Model and drawing match the spec

- Hole 1: 1/4 normal fit, diameter 0.281 to 0.290, countersink 0.531 x 82 deg on side A
- Hole 2: 1/4 normal fit, diameter 0.281 to 0.290, countersink 0.531 x 82 deg on side A
- Hole 3: 1/4 normal fit, diameter 0.281 to 0.290
- Hole 4: 1/4 normal fit, diameter 0.281 to 0.290
- Hole 5: 5/16 close fit, diameter 0.328 to 0.334

| Check | Expected | Measured in CAD | Result |
|---|---|---|---|
| thickness | 0.18750 | 0.18750 | PASS |
| inside_radius | 0.18750 | 0.18750 | PASS |
| k_factor | 0.44000 | 0.44000 | PASS |
| leg_1_length | 3.00000 | 3.00000 | PASS |
| leg_2_length | 3.00000 | 3.00000 | PASS |
| leg_3_length | 3.00000 | 3.00000 | PASS |
| leg_4_length | 3.00000 | 3.00000 | PASS |
| bend_1_angle | 90.00000 | 90.00000 | PASS |
| bend_2_angle | -90.00000 | -90.00000 | PASS |
| bend_3_angle | 90.00000 | 90.00000 | PASS |
| folded_x | 6.00000 | 6.00000 | PASS |
| folded_y | 6.00000 | 6.00000 | PASS |
| folded_width | 4.00000 | 4.00000 | PASS |
| hole_1_diameter | 0.28100 | 0.28100 | PASS |
| hole_1_along | 1.25000 | 1.25000 | PASS |
| hole_1_across | 1.00000 | 1.00000 | PASS |
| hole_1_sink_diameter | 0.53100 | 0.53100 | PASS |
| hole_1_sink_angle | 82.00000 | 82.00000 | PASS |
| hole_2_diameter | 0.28100 | 0.28100 | PASS |
| hole_2_along | 1.25000 | 1.25000 | PASS |
| hole_2_across | 3.00000 | 3.00000 | PASS |
| hole_2_sink_diameter | 0.53100 | 0.53100 | PASS |
| hole_2_sink_angle | 82.00000 | 82.00000 | PASS |
| hole_3_diameter | 0.28100 | 0.28100 | PASS |
| hole_3_along | 1.50000 | 1.50000 | PASS |
| hole_3_across | 1.00000 | 1.00000 | PASS |
| hole_4_diameter | 0.28100 | 0.28100 | PASS |
| hole_4_along | 1.50000 | 1.50000 | PASS |
| hole_4_across | 3.00000 | 3.00000 | PASS |
| hole_5_diameter | 0.32800 | 0.32800 | PASS |
| hole_5_along | 1.75000 | 1.75000 | PASS |
| hole_5_across | 2.00000 | 2.00000 | PASS |
| flat_small | 0.18750 | 0.18750 | PASS |
| flat_middle | 4.00000 | 4.00000 | PASS |
| flat_large | 11.39735 | 11.39735 | PASS |
| volume | 8.50484 | 8.50484 | PASS |
| cut_length | 35.35628 | 35.35628 | PASS |
| drawing_leg_1 | 3.00000 | 3.00000 | PASS |
| drawing_leg_2 | 3.00000 | 3.00000 | PASS |
| drawing_leg_3 | 3.00000 | 3.00000 | PASS |
| drawing_leg_4 | 3.00000 | 3.00000 | PASS |
| drawing_width | 4.00000 | 4.00000 | PASS |
| drawing_flat_width | 4.00000 | 4.00000 | PASS |
| drawing_flat_length | 11.39735 | 11.39735 | PASS |

## Material and press brake estimate

- Cut length: 35.4 in, measured in the DXF
- Material: A36
- Weight: 2.42 lb, from the volume of the CAD model
- Die opening: 1.25 in, which gives an inside radius of about 0.200 in
- Force: about 5.4 US tons for each bend
- No warnings

| Bend | Bend angle | Springback, about | First try, bend to |
|---|---|---|---|
| 1 | 90 | 0.5 to 1.1 | 90.8 |
| 2 | 90 | 0.5 to 1.1 | 90.8 |
| 3 | 90 | 0.5 to 1.1 | 90.8 |

Air bending rules of thumb. Check them against your own tooling and press brake data.

Not checked: strength, collisions with the press brake, bend order. An engineer must approve before fabrication.
