# T-001: PASS

Model and drawing match the spec

| Check | Expected | Measured in CAD | Result |
|---|---|---|---|
| thickness | 0.12500 | 0.12500 | PASS |
| inside_radius | 0.12500 | 0.12500 | PASS |
| k_factor | 0.44000 | 0.44000 | PASS |
| folded_length | 8.00000 | 8.00000 | PASS |
| folded_width | 6.00000 | 6.00000 | PASS |
| flange_1_height | 1.50000 | 1.50000 | PASS |
| bend_1_angle | 90.00000 | 90.00000 | PASS |
| bend_1_radius | 0.12500 | 0.12500 | PASS |
| flange_2_height | 1.50000 | 1.50000 | PASS |
| bend_2_angle | 90.00000 | 90.00000 | PASS |
| bend_2_radius | 0.12500 | 0.12500 | PASS |
| flange_3_height | 1.50000 | 1.50000 | PASS |
| bend_3_angle | 90.00000 | 90.00000 | PASS |
| bend_3_radius | 0.12500 | 0.12500 | PASS |
| flange_4_height | 1.50000 | 1.50000 | PASS |
| bend_4_angle | 90.00000 | 90.00000 | PASS |
| bend_4_radius | 0.12500 | 0.12500 | PASS |
| corner_1_weld_gap | 0.10000 | 0.10000 | PASS |
| corner_1_relief_width | 0.10000 | 0.10000 | PASS |
| corner_1_relief_x | 7.70000 | 7.70000 | PASS |
| corner_1_relief_y | 0.30000 | 0.30000 | PASS |
| corner_2_weld_gap | 0.10000 | 0.10000 | PASS |
| corner_2_relief_width | 0.10000 | 0.10000 | PASS |
| corner_2_relief_x | 7.70000 | 7.70000 | PASS |
| corner_2_relief_y | 5.70000 | 5.70000 | PASS |
| corner_3_weld_gap | 0.10000 | 0.10000 | PASS |
| corner_3_relief_width | 0.10000 | 0.10000 | PASS |
| corner_3_relief_x | 0.30000 | 0.30000 | PASS |
| corner_3_relief_y | 5.70000 | 5.70000 | PASS |
| corner_4_weld_gap | 0.10000 | 0.10000 | PASS |
| corner_4_relief_width | 0.10000 | 0.10000 | PASS |
| corner_4_relief_x | 0.30000 | 0.30000 | PASS |
| corner_4_relief_y | 0.30000 | 0.30000 | PASS |
| hole_1_diameter | 0.28100 | 0.28100 | PASS |
| hole_1_x | 1.50000 | 1.50000 | PASS |
| hole_1_y | 1.50000 | 1.50000 | PASS |
| hole_2_diameter | 0.28100 | 0.28100 | PASS |
| hole_2_x | 6.50000 | 6.50000 | PASS |
| hole_2_y | 1.50000 | 1.50000 | PASS |
| hole_3_diameter | 0.28100 | 0.28100 | PASS |
| hole_3_x | 1.50000 | 1.50000 | PASS |
| hole_3_y | 4.50000 | 4.50000 | PASS |
| hole_4_diameter | 0.28100 | 0.28100 | PASS |
| hole_4_x | 6.50000 | 6.50000 | PASS |
| hole_4_y | 4.50000 | 4.50000 | PASS |
| flat_length | 10.56549 | 10.56549 | PASS |
| flat_width | 8.56549 | 8.56549 | PASS |
| flat_thickness | 0.12500 | 0.12500 | PASS |
| volume | 10.17091 | 10.17091 | PASS |
| cut_length | 44.17589 | 44.17589 | PASS |
| drawing_length | 8.00000 | 8.00000 | PASS |
| drawing_width | 6.00000 | 6.00000 | PASS |
| drawing_height | 1.50000 | 1.50000 | PASS |
| drawing_flat_length | 10.56549 | 10.56549 | PASS |
| drawing_flat_width | 8.56549 | 8.56549 | PASS |

## Material and press brake estimate

- Cut length: 44.2 in, measured in the DXF
- Material: A36
- Weight: 2.89 lb, from the volume of the CAD model
- Die opening: 0.75 in, which gives an inside radius of about 0.120 in
- Force: about 7.3 US tons for the longest bend
- No warnings

| Bend | Bend angle | Springback, about | First try, bend to |
|---|---|---|---|
| 1 | 90 | 0.5 to 1.0 | 90.7 |

Air bending rules of thumb. Check them against your own tooling and press brake data.

Not checked: strength, collisions with the press brake, bend order. An engineer must approve before fabrication.
