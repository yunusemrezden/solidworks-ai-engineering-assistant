# What went wrong, and what changed

**The flat pattern check passed without checking the size.**
The first validator unfolded the part, printed the size, folded it back and reported PASS. A wrong flat length would also have passed. The check now compares the measured flat size with a hand-calculation formula. A negative test (TEST_025G) feeds it wrong dimensions and fails if they are accepted.

**The engine did not check the folded size.**
It confirmed thickness, radius, K-factor and flange count, but not length, width, flange height or bend angle. All of these are now read back from the model.

**A good rebuild was reported as a failure.**
SOLIDWORKS returned the rebuild result as a number, and VBA's `Not` on that number gave the wrong answer. The code now compares it with zero.

**The countersink call returned nothing.**
The first run of B-001 failed at hole 1. The API help describes `VertexChamDist1` and `VertexChamDist2` as the two distances of a distance-distance chamfer, but in SOLIDWORKS 2026 that call created no feature. A small probe macro tried seven argument combinations on a real part and measured the result. The distances belong in `Width` and `OtherDist`.

**A failed build did not say why.**
The report for that run only said "Build or read-back check failed". The bent bracket module now writes the step that stopped it into the report.
