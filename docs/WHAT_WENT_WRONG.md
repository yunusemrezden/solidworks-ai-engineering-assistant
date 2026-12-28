# What went wrong, and what changed

**The flat pattern check passed without checking the size.**
The first validator unfolded the part, printed the size, folded it back and reported PASS. A wrong flat length would also have passed. The check now compares the measured flat size with a hand-calculation formula. A negative test (TEST_025G) feeds it wrong dimensions and fails if they are accepted.

**The engine did not check the folded size.**
It confirmed thickness, radius, K-factor and flange count, but not length, width, flange height or bend angle. All of these are now read back from the model.

**A good rebuild was reported as a failure.**
SOLIDWORKS returned the rebuild result as a number, and VBA's `Not` on that number gave the wrong answer. The code now compares it with zero.
