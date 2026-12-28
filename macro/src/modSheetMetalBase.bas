Attribute VB_Name = "modSheetMetalBase"

Option Explicit

Public Function BuildSheetMetalBase() As Boolean

    On Error GoTo ErrorHandler

BuildSheetMetalBase = False

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swNewPart As SldWorks.ModelDoc2
    Dim swPlane As SldWorks.Feature
    Dim swSketchFeat As SldWorks.Feature
    Dim swFeat As SldWorks.Feature

    Dim swFeatMgr As Object
    Dim swFeatData As Object
    Dim swCBA As Object

    Dim status As Boolean
    Dim activationError As Long
    Dim sketchLines As Variant
    Dim stage As String

    ' =====================================
    ' ENGINEERING PARAMETERS - INCH
    ' =====================================

    Const INCH As Double = 0.0254

    Dim thickness As Double
Dim BASE_LENGTH As Double
Dim BASE_WIDTH As Double
Dim K_FACTOR As Double

    Dim insideRadius As Double
    Dim OutsideRadius As Double

    If SMParams.thickness = 0 Then
    LoadDefaultSheetMetalParameters
End If

If Not ValidateEngineeringParameters() Then
    Err.Raise 1101, , "Invalid engineering parameters."
End If

thickness = SMParams.thickness
BASE_LENGTH = SMParams.BaseLength
BASE_WIDTH = SMParams.BaseWidth
K_FACTOR = SMParams.KFactor

insideRadius = SMParams.insideRadius
OutsideRadius = SMParams.OutsideRadius

    Debug.Print "=============================="
    Debug.Print "PARAMETRIC BASE FLANGE V1.0"
    Debug.Print "=============================="

    ' =====================================
    ' 01 - CREATE NEW PART
    ' =====================================

    stage = "Create new part"

    Set swApp = Application.SldWorks
    Set swNewPart = swApp.NewPart

    If swNewPart Is Nothing Then
        Debug.Print "ERROR: New part creation failed."
        Exit Function
    End If

    DoEvents

    Set swModel = swApp.ActivateDoc3( _
        swNewPart.GetTitle, _
        False, 0, activationError)

    DoEvents

    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        Debug.Print "ERROR: Active document not found."
        Exit Function
    End If

    Debug.Print "Part: " & swModel.GetTitle

    ' =====================================
    ' 02 - SELECT FRONT PLANE
    ' =====================================

    stage = "Select front plane"

    swModel.ClearSelection2 True

    Set swPlane = _
        swModel.FeatureByName("Front Plane")

    If swPlane Is Nothing Then
        Debug.Print "ERROR: Front Plane not found."
        Exit Function
    End If

    status = swPlane.Select2(False, 0)

    DoEvents

    If swModel.SelectionManager. _
        GetSelectedObjectCount2(-1) <> 1 Then

        Debug.Print "ERROR: Plane selection failed."
        Exit Function

    End If

    Debug.Print "Plane selected"

    ' =====================================
    ' 03 - CREATE RECTANGLE
    ' =====================================

    stage = "Create rectangle"

    swModel.SketchManager.InsertSketch True

    sketchLines = _
        swModel.SketchManager.CreateCornerRectangle( _
        0, 0, 0, _
        BASE_LENGTH * INCH, _
        BASE_WIDTH * INCH, 0)

    DoEvents

    If Not swModel.GetActiveSketch2 Is Nothing Then

        swModel.SketchManager.InsertSketch True

    End If

    DoEvents

    Debug.Print "Rectangle created"

    ' =====================================
    ' 04 - SELECT SKETCH
    ' =====================================

    stage = "Select sketch"

    swModel.ClearSelection2 True

    Set swSketchFeat = _
        swModel.FeatureByName("Sketch1")

    If swSketchFeat Is Nothing Then
        Debug.Print "ERROR: Sketch1 not found."
        Exit Function
    End If

    status = swSketchFeat.Select2(False, 0)

    DoEvents

    If swModel.SelectionManager. _
        GetSelectedObjectCount2(-1) <> 1 Then

        Debug.Print "ERROR: Sketch selection failed."
        Exit Function

    End If

    Debug.Print "Sketch selected: " & _
        swSketchFeat.Name

    ' =====================================
    ' 05 - BEND ALLOWANCE
    ' =====================================

    stage = "Configure bend allowance"

    Set swFeatMgr = swModel.FeatureManager

    Set swCBA = _
        swFeatMgr.CreateCustomBendAllowance()

    swCBA.KFactor = K_FACTOR

    ' =====================================
    ' 06 - BASE FLANGE DEFINITION
    ' =====================================

    stage = "Create base flange definition"

    Set swFeatData = _
        swFeatMgr.CreateDefinition( _
        swFeatureNameID_e.swFmBaseFlange)

    If swFeatData Is Nothing Then
        Debug.Print "ERROR: Definition creation failed."
        Exit Function
    End If

    swFeatData.Initialize _
        False, True, swCBA, _
        True, 1, True, _
        0.5, 0.0001, 0.0001

    swFeatData.BendRadius = _
        insideRadius * INCH

    swFeatData.D1EndConditionDistance = 0.00508
    swFeatData.D1EndConditionType = 1
    swFeatData.D1ReverseOffset = False

    swFeatData.D2EndConditionDistance = 0.00254
    swFeatData.D2EndConditionType = 1
    swFeatData.D2ReverseOffset = False

    swFeatData.OffsetDirections = 1
    swFeatData.ReverseDirection = False
    swFeatData.ReverseThickness = False

    swFeatData.thickness = _
        thickness * INCH

    ' =====================================
    ' 07 - CREATE BASE FLANGE
    ' =====================================

    stage = "Create base flange"

    Set swFeat = _
        swFeatMgr.CreateFeature(swFeatData)

    If swFeat Is Nothing Then
        Debug.Print "ERROR: Base flange creation failed."
        Exit Function
    End If

    ' =====================================
    ' 08 - REBUILD AND DISPLAY
    ' =====================================

    stage = "Rebuild model"

    swModel.ClearSelection2 True
    swModel.ForceRebuild3 False

    swModel.ShowNamedView2 "*Isometric", 7
    swModel.ViewZoomtofit2

    ' =====================================
    ' 09 - REPORT
    ' =====================================

    Debug.Print "Feature: " & swFeat.Name
    Debug.Print "Thickness: " & thickness & " in"
    Debug.Print "Inside radius: " & insideRadius & " in"
    Debug.Print "Outside radius: " & OutsideRadius & " in"
    Debug.Print "K-Factor: " & K_FACTOR
    Debug.Print "Length: " & BASE_LENGTH & " in"
    Debug.Print "Width: " & BASE_WIDTH & " in"
    Debug.Print "STATUS: SUCCESS"
    Debug.Print "=============================="

    BuildSheetMetalBase = True

    Exit Function

ErrorHandler:

    Debug.Print "FAILED STAGE: " & stage
    Debug.Print "ERROR: " & Err.Number
    Debug.Print Err.Description

    Debug.Print "Stage: " & stage & vbCrLf & _
        "ERROR " & Err.Number & ": " & _
        Err.Description

End Function

Public Sub TEST_024A()

    If BuildSheetMetalBase() Then
        MsgBox "TEST 024A - PASS"
    Else
        MsgBox "TEST 024A - FAIL"
    End If

End Sub


' ==========================================
' TEST 025B - PARAMETRIC BASE FLANGE
' ==========================================

Public Sub TEST_025B()

    On Error GoTo Failed

    Dim swApp As SldWorks.SldWorks
    Dim swPart As SldWorks.PartDoc
    Dim vBox As Variant

    Dim actualX As Double
    Dim actualY As Double
    Dim actualZ As Double

    LoadDefaultSheetMetalParameters

    With SMParams

        .BaseLength = 10#
        .BaseWidth = 6#

        .thickness = 0.0625

        .insideRadius = .thickness
        .OutsideRadius = .insideRadius + .thickness

        .FlangeLength = 2#
        .BendAngle = 90#

        .KFactor = 0.44

    End With

    PrintEngineeringParameters

    If Not ValidateEngineeringParameters() Then
        Err.Raise 1201, , "Invalid parameters."
    End If

    If Not BuildSheetMetalBase() Then
        Err.Raise 1202, , "Base flange creation failed."
    End If

    Set swApp = Application.SldWorks
    Set swPart = swApp.ActiveDoc

    vBox = swPart.GetPartBox(True)

    actualX = MeterToInch(vBox(3) - vBox(0))
    actualY = MeterToInch(vBox(4) - vBox(1))
    actualZ = MeterToInch(vBox(5) - vBox(2))

    Debug.Print "================================"
    Debug.Print "TEST 025B - GEOMETRY CHECK"
    Debug.Print "================================"

    Debug.Print "Actual X: " & actualX & " in"
    Debug.Print "Actual Y: " & actualY & " in"
    Debug.Print "Actual Z: " & actualZ & " in"

    If Abs(actualX - SMParams.BaseLength) > _
        SMParams.Tolerance Then
        Err.Raise 1203, , "Length mismatch."
    End If

    If Abs(actualY - SMParams.BaseWidth) > _
        SMParams.Tolerance Then
        Err.Raise 1204, , "Width mismatch."
    End If

    If Abs(actualZ - SMParams.thickness) > _
        SMParams.Tolerance Then
        Err.Raise 1205, , "Thickness mismatch."
    End If

    Debug.Print "LENGTH: PASS"
    Debug.Print "WIDTH: PASS"
    Debug.Print "THICKNESS: PASS"
    Debug.Print "STATUS: PASS"
    Debug.Print "================================"

    LoadDefaultSheetMetalParameters

    MsgBox "TEST 025B - PASS"

    Exit Sub

Failed:

    Debug.Print "TEST 025B - FAIL"
    Debug.Print "ERROR: " & Err.Number
    Debug.Print Err.Description

    LoadDefaultSheetMetalParameters

    MsgBox "TEST 025B - FAIL"

End Sub



