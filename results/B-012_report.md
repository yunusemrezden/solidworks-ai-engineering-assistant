# B-012: PASS

Model and drawing match the spec. Bending: see warnings

- Hole 1: 1/4 normal fit, diameter 0.281 to 0.290

| Check | Expected | Measured in CAD | Result |
|---|---|---|---|
| thickness | 0.12500 | 0.12500 | PASS |
| inside_radius | 0.12500 | 0.12500 | PASS |
| k_factor | 0.44000 | 0.44000 | PASS |
| leg_1_length | 0.38000 | 0.38000 | PASS |
| leg_2_length | 3.00000 | 3.00000 | PASS |
| leg_3_length | 0.38000 | 0.38000 | PASS |
| bend_1_angle | -90.00000 | -90.00000 | PASS |
| bend_2_angle | -90.00000 | -90.00000 | PASS |
| folded_x | 0.50500 | 0.50500 | PASS |
| folded_y | 3.25000 | 3.25000 | PASS |
| folded_width | 4.00000 | 4.00000 | PASS |
| hole_1_diameter | 0.28100 | 0.28100 | PASS |
| hole_1_along | 1.50000 | 1.50000 | PASS |
| hole_1_across | 2.00000 | 2.00000 | PASS |
| flat_small | 0.12500 | 0.12500 | PASS |
| flat_middle | 3.82549 | 3.82549 | PASS |
| flat_large | 4.00000 | 4.00000 | PASS |
| volume | 1.91677 | 1.91677 | PASS |
| cut_length | 16.53376 | 16.53376 | PASS |
| drawing_leg_1 | 0.38000 | 0.38000 | PASS |
| drawing_leg_2 | 3.00000 | 3.00000 | PASS |
| drawing_leg_3 | 0.38000 | 0.38000 | PASS |
| drawing_width | 4.00000 | 4.00000 | PASS |
| drawing_flat_width | 4.00000 | 4.00000 | PASS |
| drawing_flat_length | 3.82549 | 3.82549 | PASS |

## Material and press brake estimate

- Cut length: 16.5 in, measured in the DXF
- Material: 304
- Weight: 0.55 lb, from the volume of the CAD model
- Die opening: 0.75 in, which gives an inside radius of about 0.158 in
- Force: about 5.6 US tons for each bend
- WARNING: Radius: air bending gives about 0.158 instead of 0.125
- WARNING: Bend 1: leg is 0.505 outside and the die needs 0.530
- WARNING: Bend 2: leg is 0.505 outside and the die needs 0.530

| Bend | Bend angle | Springback, about | First try, bend to |
|---|---|---|---|
| 1 | 90 | 2.1 to 3.8 | 92.9 |
| 2 | 90 | 2.1 to 3.8 | 92.9 |

Air bending rules of thumb. Check them against your own tooling and press brake data.

Not checked: strength, collisions with the press brake, bend order. An engineer must approve before fabrication.
