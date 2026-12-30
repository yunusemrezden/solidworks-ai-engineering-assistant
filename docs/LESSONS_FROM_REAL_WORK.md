# Lessons from real work

Each entry has a problem, its cause, the result and the solution. No customer, job, part number, drawing, size or file path belongs in this file.

Add one row when a problem is solved. If the same cause appears again, improve the old row instead of adding a new one.

After every addition or change, show the owner what was added, where and why. Nothing is added silently. The owner decides what stays.

## Reading a drawing

| Problem | Cause | Result | Solution |
|---|---|---|---|
| A size is missing on the drawing | The detail was drawn but not dimensioned, or copied from another job | A scaled size looks like a real one and gets cut | Keep three sources apart: written, scaled, assumed. Only a written size is `confirmed`. Ask before cutting |
| Two views show the same item in different sizes | One view is old, copied or simplified | Two almost equal parts in the model | Report both values and the scale of each view, then ask. Do not pick one silently |
| A note points to a detail number that is not on the sheet | The detail was copied from another job | Other details on that sheet may be wrong too | Treat it as a warning for the whole sheet |
| A count does not match its own total | N counts holes in one place and spaces in another | One hole too many or too few | Always check that N x P = L |
| Two opposite bends do not fit into the written height | Each bend uses thickness plus inside radius, and nobody added them up. The usual rule "inside radius = thickness" can be impossible in a low offset | The part can be drawn but not bent | Add up 2 x (thickness + radius) before modelling (`bend_room.py`). Below the height it is only possible, not easy: ask the operator about an offset (joggle) die, his smallest radius and his smallest distance between bends. Never change a written height |
| The second bend of an offset does not lie on the die | The first bend is closer than half of the die opening | The sheet falls into the die, and height and angle are wrong | Compare the flat metal between the second bend line and the first bend with half of the die (`bend_room.py --die`). A smaller inside radius gives more room, but the risk of a crack grows: bend one sample first, across the rolling direction, and measure it |
| A change of a size looks harmless on the part drawing | Nobody looked at the assembly sheet, where the size touches another part | The part can be bent easily and does not fit | Read the assembly sheets before modelling and write down what every overall size depends on. Then decide which size may move: the inside radius often may, a height between two nuts may not |
| The drawing was finished before the press brake operator saw it | The radius was assumed without asking for the die | Model, flat pattern and drawing are made twice | Ask for the die, the smallest radius and the smallest distance between bends first, with a simple sketch |
| The drawing shows a sharp inside corner and no radius | The designer drew the shape, not the bend | The flat length depends on a number that nobody gave | Treat the radius as assumed, say so, and wait for the operator before cutting |
| The order and the drawing name different material or thickness | The order was changed later, or simplified | The part is right on one paper and wrong on the other | Show both side by side and let a person decide. If the thickness changes, keep the outside sizes and say that the inside gets smaller |
| A slot has a position but no size | The designer knew the screw, not the reader | A scaled size looks like a written one | Scale it, mark it `scaled`, and compare it with the screw size |

## Changing a model

| Problem | Cause | Result | Solution |
|---|---|---|---|
| The gap is half of the number in the sketch | The dimension goes to a centerline and shows the doubled value | The part looks right in the sketch but is wrong | Measure the finished model, not the sketch |
| A change is correct in one configuration and missing in the other | New features are suppressed in the other configurations | The mirrored part is made to the old size | Unsuppress the feature there and check every configuration after every change |
| A mirror disappeared after deleting a small feature | The mirror used a body of the deleted feature | The second configuration is empty or wrong | Remove the link first, delete second, then check that the children still exist |
| A larger washer fits almost everywhere | Only a typical position was checked | It hits a rib at a few holes | Calculate the smallest gap over all positions |
| A hole column is missing | The pattern is irregular and only its settings were compared | Parts do not bolt together | List every hole position from the drawing and from the model, then compare the lists |
| The CAD program crashed with unsaved work | A macro ran while another file had unsaved changes | Work can be lost | Save a copy first, and save after every checked step |

## Cut lists and drawings

| Problem | Cause | Result | Solution |
|---|---|---|---|
| Item numbers changed by themselves | Bodies that become equal are grouped, bodies that become different are split | Labels and list do not match | After a change, check names and quantities in every configuration and after reopening the file |
| A quantity in a note is wrong after a change | Typed text does not follow the model | The shop makes the old quantity | Compare every typed quantity with the cut list |
| A part note disappeared | The note belonged to a view that was deleted | The part has no information on the drawing | Count the part notes before and after |
| Etched weld lines end up on the wrong face | The face that is up in the flat pattern was not compared with the folded part | The welder cannot see them | Etch the face that the other part touches. Other part inside the bend: with the etched face up, the bends read UP. Other part outside: they read DOWN. A mirrored part needs its own flat pattern |
| Etched lines stay behind when a part moves | The lines were drawn by hand | The part is welded in the old place | Make the etch sketch in the folded model with Convert Entities, so that it follows the part. Keep it as the last sketch before the flat pattern |
| A long etched line can tear the part | The line runs to the edge, or the material is aluminum | A crack starts at the edge or along the line | Steel: run the line across the part and stop 3/8 in before each edge. Aluminum: no long lines across the part |
| A part needs weld lines inside and a name outside | A laser marks only one face in one setup | One of the two is on the wrong side | Put the name on a part whose outside face has no weld lines, or mark it in a second step |
| The laser cuts or ignores an etched line, or nobody can read it on paper | The PDF and the laser file need different colors, and the color was not changed | Scrap, or a missing mark | PDF: magenta, because yellow cannot be read on white. Laser file: yellow on the etch layer, if the laser reads the color. Check the color in both files after the export |
| The welder does not know which pieces belong together | Similar pieces without a mark at the joint | Pieces welded in the wrong place | Etch the same letters on both sides of each joint (AA to AA, BB to BB), next to the edge, on the same face as the weld lines. Etch the part name in the middle |
| Descriptions in the parts list change by themselves in a file with a left and a right hand | Both hands share the cut list of one file | One hand shows the wrong description | One part file for each hand, then link the drawing of that hand to it |
| An etched line lies on the cut line of a tab | The line follows the bend or the neighbour and ignores the outline | A mark on the edge, or a second cut | Compare every etched line with the outline of the flat pattern and shorten it |
| A balloon points to the wrong part | It was attached to a point where two parts meet, or to an edge behind another part | Two balloons show the same item, another item has none | Attach the balloon to a face or edge that nothing covers. Count the balloons against the parts list |
| The shop has no flat pattern of a flat plate | The plate was modelled as a plain solid, or shown in a normal view | A second way of working for the same material | Every part cut from sheet or plate is a sheet metal body and is shown in its flat pattern |
| A gusset leaves a gap at the wall | A square corner would hit the bend radius, so the gusset was moved away | One side can not be welded | Move it to the wall and cut the corner |
| All checks passed but the sheet was not usable | A visible sketch line crossed the views, and a table lost its header | The drawing looks wrong to the reader | A person looks at every sheet |
| Nobody can read the print | The text was chosen for the screen. A 34 x 22 sheet on Letter paper shrinks to a third | A correct drawing that the shop can not use | Choose the paper first. Text height on the sheet = wanted height on paper x sheet width / paper width. 0.3 on a 34 x 22 sheet gives about 0.1 on Letter |
| The flat pattern was not at 1:1 | The whole sheet got one scale to fill the page | The laser file has the wrong size, and the information box says so too | The flat pattern view and the sheet are always 1:1. Only folded views may have another scale, written below the view |
| Dimension texts lie on top of each other | All texts were placed at the middle of the view | Unreadable, although every value is right | Place each text at the middle of its own dimension, and outside when it does not fit |

## SOLIDWORKS API (2026, late bound VBA)

| Problem | Cause | Result | Solution |
|---|---|---|---|
| `InsertMoveCopyBody2` returns nothing | Bodies were selected without a mark | No feature | Select the bodies with mark 1 |
| `InsertSheetMetalBaseFlange2` returns nothing | The sketch had several separate closed profiles | No feature | Make one flange, then pattern the body |
| `InsertSheetMetalBaseFlange2` returns nothing for a tight offset | The profile had sharp corners and two opposite bends close together. The cause inside SOLIDWORKS is not known | No feature | Draw the bend arcs in the sketch: line, arc, line, arc, line. The same part was then built, and its flat length was equal to the hand calculation |
| The macro waits at a `Modify` window | A dimension between two sketch lines drives them, so SOLIDWORKS asks for the value | The run stops until somebody clicks | Turn off "Input dimension value" (`SetUserPreferenceToggle 10, False`) and restore it at the end |
| A note of the template can not be deleted | It belongs to the sheet format | Two information boxes on one sheet | `EditTemplate`, select it by name with `SelectByID2`, delete, `EditSheet` |
| A drawing is not closed by its file name | The title of an open drawing also holds the sheet name | The file stays locked and can not be replaced | `QuitDoc doc.GetTitle` |
| A slot center has no point to dimension to | A slot has two arc centers and no middle | The dimension goes to the wrong point | Draw a small cross in the view and dimension to it |
| The flat pattern is a mirror picture of the front view | SOLIDWORKS shows the other face | Hard to compare, and the bends read DOWN | `View.FlipView`, then compare one hole position with the front view |
| Sheet metal thickness is on the wrong side | `ReverseThickness` has no effect on a closed profile | The part sits inside its neighbour | Change `ReverseDirection` |
| Every point lands at 0, 0, 0 | `MathUtility.CreatePoint` got a typed array | Holes in the wrong place | Pass a Variant that holds the array |
| New sketch points move | They snap to old geometry | Wrong position | Set `SketchManager.AddToDB = True` while drawing |
| Saving a PDF by code reports success, but there is no file | The sheet is larger than 200 in | A missing PDF looks like a success | Print to PDF instead, and check that the file exists after every export |
| A text macro does nothing and shows no message | A compile error stays silent when the macro is started with Run | No log, no result | Open it with Edit and use Debug > Compile. Check that the log exists |
| A variable name does not compile | `Me` and `Mid` are reserved, and capital letters make no difference | Silent failure, see above | Do not use `mE` or `mId` |
| Clicks land in the wrong window | Several screen steps were sent at once and the first one failed | Commands start in an open drawing | Send one group at a time, look at the screen, and close a touched file without saving |
| Only one flat pattern opens in a part with several bent bodies | SOLIDWORKS unfolds one body at a time | The other pieces have no flat pattern | One configuration for each bent body. Suppress the other pieces there, then unsuppress the flat pattern again |
| The information box shows the name of another part | The cut list has other groups in a flat pattern configuration | A wrong name on the shop drawing | Hang the box on the folded view, in the main configuration |
| The parts list says "Sheet" | SOLIDWORKS writes its own text into Description for sheet metal | The shop does not know the part | Put the text into a property with another name and show that one |
| `Description` of a sheet metal cut list item is not written | SOLIDWORKS keeps it for itself. `Add3` returns 1 and raises no error | The macro thinks that the text is there | Check the answer of every `Add3`, read the value back, and use a property with another name |
| All plates get the thickness of another plate | Every new sheet metal body changes the default thickness of the part, and bodies without a value of their own follow it | Wrong thickness after the next rebuild, although the build looked right | Override the default for every piece that differs from the last one (`AccessSelections`, `SetOverrideDefaultParameter True`, `ModifyDefinition`), then measure all bodies again |
| The first plate disappears when it is unfolded | It had an override although it was equal to the default | No flat pattern | Override only the pieces that differ |
| A view of a flat configuration shows other pieces too | `View.Bodies` does not work there | Two or three pieces in one view | Suppress the other pieces in that configuration |
| The run waits at a `PDF Export` window | No sheets were chosen in the code | The run stops until somebody clicks | `GetExportFileData(1)`, `SetSheets 1, Empty`, and pass it to `SaveAs` |
| SOLIDWORKS does not answer after a test and files stay open | Not proven. It did not happen again after the macro released its references to the closed files and was started from a routine, not from the Immediate window | The program has to be closed in the Task Manager | Set all module variables to `Nothing` at the end of a run |
| A Sub stops without an error | `On Error Resume Next` in the caller hides it and skips the rest | Missing results look like a success | Write a log line at the end of every Sub |
| The log is empty after a crash | The file was still open | The failing step is unknown | Open, write and close the log for every line |

## From a public guide, not needed yet

Source: Tim Brenner, "Build your first SOLIDWORKS add-in with Claude" (public gist, December 2026). Two of its points are in the macro now: read every property back, and check the flat size in the cut list. One is open: exporting the flat pattern of one body with the SOLIDWORKS command can hide the other bodies. Our welded assemblies do not use that command.

## Not in the program yet

The state of all candidates is in `PROJECT_STATUS.md`.
