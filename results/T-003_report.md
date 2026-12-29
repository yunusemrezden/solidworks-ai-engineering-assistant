# T-003: PASS

Model and drawing match the spec. Bending: see warnings

| Check | Expected | Measured in CAD | Result |
|---|---|---|---|
| thickness | 0.12500 | 0.12500 | PASS |
| inside_radius | 0.12500 | 0.12500 | PASS |
| k_factor | 0.44000 | 0.44000 | PASS |
| folded_length | 4.00000 | 4.00000 | PASS |
| folded_width | 4.00000 | 4.00000 | PASS |
| flange_1_height | 1.25000 | 1.25000 | PASS |
| bend_1_angle | 90.00000 | 90.00000 | PASS |
| bend_1_radius | 0.12500 | 0.12500 | PASS |
| flange_2_height | 1.25000 | 1.25000 | PASS |
| bend_2_angle | 90.00000 | 90.00000 | PASS |
| bend_2_radius | 0.12500 | 0.12500 | PASS |
| corner_1_weld_gap | 0.10000 | 0.10000 | PASS |
| corner_1_relief_width | 0.10000 | 0.10000 | PASS |
| corner_1_relief_x | 3.70000 | 3.70000 | PASS |
| corner_1_relief_y | 0.30000 | 0.30000 | PASS |
| flat_length | 5.03274 | 5.03274 | PASS |
| flat_width | 5.03274 | 5.03274 | PASS |
| flat_thickness | 0.12500 | 0.12500 | PASS |
| volume | 2.97453 | 2.97453 | PASS |
| cut_length | 20.72667 | 20.72667 | PASS |
| drawing_length | 4.00000 | 4.00000 | PASS |
| drawing_width | 4.00000 | 4.00000 | PASS |
| drawing_height | 1.25000 | 1.25000 | PASS |
| drawing_flat_length | 5.03274 | 5.03274 | PASS |
| drawing_flat_width | 5.03274 | 5.03274 | PASS |

## Material and press brake estimate

- Cut length: 20.7 in, measured in the DXF
- Material: 304
- Weight: 0.86 lb, from the volume of the CAD model
- Die opening: 0.75 in, which gives an inside radius of about 0.158 in
- Force: about 5.1 US tons for the longest bend
- WARNING: Radius: air bending gives about 0.158 instead of 0.125

| Bend | Bend angle | Springback, about | First try, bend to |
|---|---|---|---|
| 1 | 90 | 2.1 to 3.8 | 92.9 |

Air bending rules of thumb. Check them against your own tooling and press brake data.

Not checked: strength, collisions with the press brake, bend order. An engineer must approve before fabrication.
