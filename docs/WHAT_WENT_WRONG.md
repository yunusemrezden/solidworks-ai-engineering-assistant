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

**The same trap came back in the drawing module.**
The flat pattern DXF was perfect, yet the macro reported that it was not written. SOLIDWORKS returned 1 for True, and in VBA `Not 1` is -2, which also counts as True. The new module compares API results with `False` and never writes `Not` before an API call.

**An AI marked its own value as confirmed.**
Claude wrote the form for B-007 and called a hole position confirmed, although the request never gives that number. A new check, which looks for every confirmed number in the request, caught it on its first run.

**The first drawing was correct but not usable.**
Every dimension matched, but the hole table ran off the sheet and two dimensions overlapped. Automatic checks did not see that. A person has to look at the drawing.

**Labels landed on top of the angles.**
The first drawing with slanted bends passed every check, but the leg labels of B-009 were printed over each other. The first fix had a wrong sign and moved the labels to the crowded side. Both errors were found by looking at the drawing, not by the checks.

**The flat pattern DXF would have cut the bend lines.**
SOLIDWORKS put the bend lines on the same layer as the outline, only in gray. A laser that sorts by layer could cut the part into strips. All size checks had passed. The bend lines are now removed and replaced by etched marks, and the check fails if one is left on the cut layer.

**A laser would have cut the countersinks as large holes.**
When the countersink is on the face that the laser sees, SOLIDWORKS also writes its outer circle into the flat pattern. The 0.281 hole of B-007 would have become a 0.531 hole. The files were already published. A new check, which compares the total cut length with the request, failed on its first run and showed the error. The outer circles are now removed.

**A radius that SOLIDWORKS did not use.**
The first tray had the right sheet metal radius in its settings, and that check passed. But the walls were 0.027 in too short, because the bend call built almost sharp bends. The size checks caught it. Every bend of a tray is now measured on the model itself, not only read from the settings.
