# T-002: PASS

Model and drawing match the spec

| Check | Expected | Measured in CAD | Result |
|---|---|---|---|
| thickness | 0.12500 | 0.12500 | PASS |
| inside_radius | 0.12500 | 0.12500 | PASS |
| k_factor | 0.44000 | 0.44000 | PASS |
| folded_length | 10.00000 | 10.00000 | PASS |
| folded_width | 5.00000 | 5.00000 | PASS |
| flange_1_height | 1.00000 | 1.00000 | PASS |
| bend_1_angle | 90.00000 | 90.00000 | PASS |
| bend_1_radius | 0.12500 | 0.12500 | PASS |
| flange_2_height | 2.00000 | 2.00000 | PASS |
| bend_2_angle | 90.00000 | 90.00000 | PASS |
| bend_2_radius | 0.12500 | 0.12500 | PASS |
| flange_3_height | 1.50000 | 1.50000 | PASS |
| bend_3_angle | 90.00000 | 90.00000 | PASS |
| bend_3_radius | 0.12500 | 0.12500 | PASS |
| corner_1_weld_gap | 0.10000 | 0.10000 | PASS |
| corner_1_relief_width | 0.10000 | 0.10000 | PASS |
| corner_1_relief_x | 9.70000 | 9.70000 | PASS |
| corner_1_relief_y | 0.30000 | 0.30000 | PASS |
| corner_2_weld_gap | 0.10000 | 0.10000 | PASS |
| corner_2_relief_width | 0.10000 | 0.10000 | PASS |
| corner_2_relief_x | 9.70000 | 9.70000 | PASS |
| corner_2_relief_y | 4.70000 | 4.70000 | PASS |
| hole_1_slot_width | 0.28100 | 0.28100 | PASS |
| hole_1_slot_length | 1.00000 | 1.00000 | PASS |
| hole_1_x | 2.50000 | 2.50000 | PASS |
| hole_1_y | 2.00000 | 2.00000 | PASS |
| hole_2_diameter | 0.34400 | 0.34400 | PASS |
| hole_2_x | 7.00000 | 7.00000 | PASS |
| hole_2_y | 3.00000 | 3.00000 | PASS |
| flat_length | 11.78274 | 11.78274 | PASS |
| flat_width | 7.06549 | 7.06549 | PASS |
| flat_thickness | 0.12500 | 0.12500 | PASS |
| volume | 9.76157 | 9.76157 | PASS |
| cut_length | 42.28935 | 42.28935 | PASS |
| drawing_length | 10.00000 | 10.00000 | PASS |
| drawing_width | 5.00000 | 5.00000 | PASS |
| drawing_height | 2.00000 | 2.00000 | PASS |
| drawing_flat_length | 11.78274 | 11.78274 | PASS |
| drawing_flat_width | 7.06549 | 7.06549 | PASS |

## Material and press brake estimate

- Cut length: 42.3 in, measured in the DXF
- Material: 5052-H32
- Weight: 0.95 lb, from the volume of the CAD model
- Die opening: 1.0 in, which gives an inside radius of about 0.120 in
- Force: about 4.0 US tons for the longest bend
- No warnings

| Bend | Bend angle | Springback, about | First try, bend to |
|---|---|---|---|
| 1 | 90 | 1.4 to 1.9 | 91.6 |

Air bending rules of thumb. Check them against your own tooling and press brake data.

Not checked: strength, collisions with the press brake, bend order. An engineer must approve before fabrication.
