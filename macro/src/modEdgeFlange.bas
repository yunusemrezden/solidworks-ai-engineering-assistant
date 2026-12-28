Attribute VB_Name = "modEdgeFlange"

Option Explicit

Public Function BuildEdgeFlange() As Boolean

    On Error GoTo ErrorHandler

    BuildEdgeFlange = False

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swEdge As SldWorks.Edge
    Dim swEntity As SldWorks.Entity
    Dim swSketch As SldWorks.Sketch
    Dim swFeature As SldWorks.Feature
    Dim swLine As SldWorks.SketchLine
    Dim swStart As SldWorks.SketchPoint
    Dim swEnd As SldWorks.SketchPoint

    Dim edgeArray(0) As SldWorks.Edge
    Dim sketchArray(0) As SldWorks.Sketch

    Dim vEdges As Variant
    Dim vSketches As Variant
    Dim segments As Variant

    Dim status As Boolean
    Dim rebuildOK As Long
    Dim sketchOpened As Boolean
    Dim options As Long
    Dim stage As String

    Const INCH As Double = 0.0254
    Const PI As Double = 3.14159265358979

    Dim FLANGE_LENGTH As Double
Dim BEND_ANGLE As Double
Dim thickness As Double
Dim insideRadius As Double

    Dim angleRad As Double
    Dim flangeLengthM As Double

    stage = "Load engineering parameters"

If SMParams.thickness = 0 Then
    LoadDefaultSheetMetalParameters
End If

If Not ValidateEngineeringParameters() Then
    Err.Raise 1401, , "Invalid engineering parameters."
End If

FLANGE_LENGTH = SMParams.FlangeLength
BEND_ANGLE = SMParams.BendAngle
thickness = SMParams.thickness
insideRadius = SMParams.insideRadius

angleRad = BEND_ANGLE * PI / 180#
flangeLengthM = FLANGE_LENGTH * INCH

    Debug.Print "========================"
    Debug.Print "PARAMETRIC EDGE FLANGE V1.0"
Debug.Print "Target flange length: " & FLANGE_LENGTH
Debug.Print "Target bend angle: " & BEND_ANGLE
Debug.Print "Target thickness: " & thickness
Debug.Print "Target inside radius: " & insideRadius
    Debug.Print "========================"

    ' =====================================
    ' 01 - ACTIVE DOCUMENT
    ' =====================================

    stage = "Get active document"

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        Err.Raise 1001, , "No active document."
    End If

    If swModel.GetType <> swDocPART Then
        Err.Raise 1002, , "Part document required."
    End If

    If Not swModel.GetActiveSketch2 Is Nothing Then
        Err.Raise 1014, , "Close active sketch first."
    End If

    ' =====================================
    ' 02 - READ SELECTED EDGE
    ' =====================================

    stage = "Get selected edge"

    If swModel.SelectionManager. _
        GetSelectedObjectCount2(-1) <> 1 Then

        Err.Raise 1003, , "Select one edge."

    End If

    If swModel.SelectionManager. _
        GetSelectedObjectType3(1, -1) _
        <> swSelEDGES Then

        Err.Raise 1004, , "Selected object is not an edge."

    End If

    Set swEdge = swModel.SelectionManager. _
        GetSelectedObject6(1, -1)

    Debug.Print "Edge selected"

    ' =====================================
    ' 03 - CREATE FLANGE SKETCH
    ' =====================================

    stage = "Create flange sketch"

    Set swFeature = _
        swModel.InsertSketchForEdgeFlange( _
        swEdge, angleRad, False)

    If swFeature Is Nothing Then
        Err.Raise 1005, , "Flange sketch creation failed."
    End If

    sketchOpened = True

    Debug.Print "Sketch created: " & swFeature.Name

    DoEvents

    Set swSketch = swModel.GetActiveSketch2

    If swSketch Is Nothing Then

        swModel.ClearSelection2 True

        status = swFeature.Select2(False, 0)

        DoEvents

        Debug.Print "Sketch Select2 result: " & status

        Debug.Print "Selection count: " & _
            swModel.SelectionManager.GetSelectedObjectCount2(-1)

        swModel.EditSketch

        DoEvents

        Set swSketch = swModel.GetActiveSketch2

    End If

    If swSketch Is Nothing Then
        Err.Raise 1006, , "Flange sketch not active."
    End If

    Debug.Print "Flange sketch active: PASS"

    ' =====================================
    ' 04 - CONVERT SELECTED EDGE
    ' =====================================

    stage = "Convert flange edge"

    swModel.ClearSelection2 True

    Set swEntity = swEdge

    status = swEntity.Select4(False, Nothing)

    DoEvents

    Debug.Print "Edge Select4 result: " & status

    Debug.Print "Selection count: " & _
        swModel.SelectionManager.GetSelectedObjectCount2(-1)

    If swModel.SelectionManager. _
        GetSelectedObjectCount2(-1) <> 1 Then

        Err.Raise 1008, , "Edge selection count invalid."

    End If

    If swModel.SelectionManager. _
        GetSelectedObjectType3(1, -1) <> swSelEDGES Then

        Err.Raise 1009, , "Selected object is not an edge."

    End If

    status = _
        swModel.SketchManager.SketchUseEdge(False)

    DoEvents

    Debug.Print "SketchUseEdge result: " & status

    segments = swSketch.GetSketchSegments

    If IsEmpty(segments) Then
        Err.Raise 1010, , "Converted edge not found."
    End If

    If Not IsArray(segments) Then
        Err.Raise 1011, , "Invalid sketch segments."
    End If

    Debug.Print "Converted segments: " & _
        (UBound(segments) - LBound(segments) + 1)

    Debug.Print "Convert flange edge: PASS"

    Set swLine = segments(LBound(segments))

    Set swStart = swLine.GetStartPoint2
    Set swEnd = swLine.GetEndPoint2

    ' =====================================
    ' 05 - CREATE RECTANGULAR PROFILE
    ' =====================================

    stage = "Create flange profile"

    Dim x1 As Double
    Dim y1 As Double
    Dim x2 As Double
    Dim y2 As Double

    x1 = swStart.X
    y1 = swStart.Y

    x2 = swEnd.X
    y2 = swEnd.Y

    Dim dx As Double
    Dim dy As Double
    Dim edgeLength As Double

    dx = x2 - x1
    dy = y2 - y1

    edgeLength = Sqr(dx * dx + dy * dy)

    If edgeLength < 0.000001 Then
        Err.Raise 1011, , "Invalid edge length."
    End If

    Dim offsetX As Double
    Dim offsetY As Double

    offsetX = -dy / edgeLength * flangeLengthM
    offsetY = dx / edgeLength * flangeLengthM

    If offsetY < 0 Then
        offsetX = -offsetX
        offsetY = -offsetY
    End If

    swModel.SetAddToDB True

    swModel.CreateLine2 _
        x1, y1, 0#, _
        x1 + offsetX, y1 + offsetY, 0#

    swModel.CreateLine2 _
        x1 + offsetX, y1 + offsetY, 0#, _
        x2 + offsetX, y2 + offsetY, 0#

    swModel.CreateLine2 _
        x2 + offsetX, y2 + offsetY, 0#, _
        x2, y2, 0#

    swModel.SetAddToDB False

    swModel.InsertSketch2 True

    DoEvents

    If Not swModel.GetActiveSketch2 Is Nothing Then
        Err.Raise 1015, , "Flange sketch did not close."
    End If

    sketchOpened = False

    Debug.Print "Flange profile created"
    Debug.Print "Edge length: " & edgeLength / INCH

    ' =====================================
    ' 06 - CREATE EDGE FLANGE
    ' =====================================

    stage = "Create edge flange"

    Set edgeArray(0) = swEdge
    Set sketchArray(0) = swSketch

    vEdges = edgeArray
    vSketches = sketchArray

    options = _
        swInsertEdgeFlangeUseDefaultRadius + _
        swInsertEdgeFlangeUseDefaultRelief

    Set swFeature = _
        swModel.FeatureManager. _
        InsertSheetMetalEdgeFlange2( _
        (vEdges), _
        (vSketches), _
        options, _
        angleRad, _
        insideRadius * INCH, _
        swFlangePositionTypeMaterialInside, _
        flangeLengthM, _
        swSheetMetalReliefNone, _
        0#, 0#, 0#, _
        swFlangeDimTypeInnerVirtualSharp, _
        Nothing)

    If swFeature Is Nothing Then
        Err.Raise 1012, , "Edge flange creation failed."
    End If

    Debug.Print "Feature created: " & swFeature.Name

        ' =====================================
    ' 07 - REBUILD MODEL
    ' =====================================

    stage = "Rebuild model"

    swModel.ClearSelection2 True

    DoEvents

    rebuildOK = CLng(swModel.ForceRebuild3(False))

    DoEvents

    Debug.Print "Rebuild numeric result: " & rebuildOK

    If rebuildOK = 0 Then

        Err.Raise 1013, , "Rebuild failed."

    End If

    Debug.Print "Rebuild: PASS"

    ' =====================================
    ' 08 - DISPLAY MODEL
    ' =====================================

    stage = "Display model"

    swModel.ShowNamedView2 "*Isometric", 7
    swModel.ViewZoomtofit2

    ' =====================================
    ' 09 - SUCCESS REPORT
    ' =====================================

    Debug.Print "Feature: " & swFeature.Name
    Debug.Print "Flange length: " & FLANGE_LENGTH & " in"
    Debug.Print "Bend angle: " & BEND_ANGLE & " deg"
    Debug.Print "STATUS: SUCCESS"
    Debug.Print "========================"

    BuildEdgeFlange = True

    Exit Function

ErrorHandler:

    Debug.Print "FAILED STAGE: " & stage
    Debug.Print "ERROR: " & Err.Number
    Debug.Print Err.Description

    On Error Resume Next

    If Not swModel Is Nothing Then

        swModel.SetAddToDB False

        If sketchOpened Then

            If Not swModel.GetActiveSketch2 Is Nothing Then
                swModel.InsertSketch2 True
            End If

        End If

        swModel.ClearSelection2 True

    End If

    On Error GoTo 0

    BuildEdgeFlange = False

End Function

' =====================================
' STANDALONE TEST
' =====================================

Public Sub TEST_024B()

    If BuildEdgeFlange() Then

        MsgBox "TEST 024B - PASS"

    Else

        MsgBox "TEST 024B - FAIL"

    End If

End Sub


' ==========================================
' TEST 025D - PARAMETRIC EDGE FLANGE
' ==========================================

Public Sub TEST_025D()

    On Error GoTo Failed

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swPart As SldWorks.PartDoc
    Dim swFeat As SldWorks.Feature

    Dim vBox As Variant
    Dim vBodies As Variant

    Dim actualX As Double
    Dim actualY As Double
    Dim actualZ As Double

    Dim expectedZ As Double
    Dim flangeCount As Long
    Dim bodyCount As Long

    Const INCH As Double = 0.0254

    ' 01 - Engineering parameters

    LoadDefaultSheetMetalParameters

    With SMParams

        .BaseLength = 10#
        .BaseWidth = 6#

        .thickness = 0.0625
        .insideRadius = .thickness
        .OutsideRadius = .insideRadius + .thickness

        .FlangeLength = 2#
        .BendAngle = 90#

    End With

    PrintEngineeringParameters

    ' 02 - Build base flange

    If Not BuildSheetMetalBase() Then
        Err.Raise 1402, , "Base flange failed."
    End If

    ' 03 - Detect target edge

    If Not DetectTargetEdge() Then
        Err.Raise 1403, , "Edge detection failed."
    End If

    ' 04 - Build parametric edge flange

    If Not BuildEdgeFlange() Then
        Err.Raise 1404, , "Edge flange failed."
    End If

    ' 05 - Read actual geometry

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    Set swPart = swModel

    vBox = swPart.GetPartBox(True)

    If Not IsArray(vBox) Then
        Err.Raise 1405, , "Bounding box unavailable."
    End If

    actualX = Abs(vBox(3) - vBox(0)) / INCH
    actualY = Abs(vBox(4) - vBox(1)) / INCH
    actualZ = Abs(vBox(5) - vBox(2)) / INCH

    expectedZ = SMParams.FlangeLength + _
                SMParams.thickness

    ' 06 - Count solid bodies

    vBodies = swPart.GetBodies2(swSolidBody, False)

    If IsArray(vBodies) Then

        bodyCount = UBound(vBodies) - _
                    LBound(vBodies) + 1

    End If

    ' 07 - Count edge flange features

    Set swFeat = swModel.FirstFeature

    Do While Not swFeat Is Nothing

        If swFeat.GetTypeName2 = "EdgeFlange" Then
            flangeCount = flangeCount + 1
        End If

        Set swFeat = swFeat.GetNextFeature

    Loop

    ' 08 - Geometry validation

    Debug.Print "================================"
    Debug.Print "TEST 025D - GEOMETRY CHECK"
    Debug.Print "================================"

    Debug.Print "Expected X: " & SMParams.BaseLength
    Debug.Print "Actual X: " & actualX

    Debug.Print "Expected Y: " & SMParams.BaseWidth
    Debug.Print "Actual Y: " & actualY

    Debug.Print "Expected Z: " & expectedZ
    Debug.Print "Actual Z: " & actualZ

    Debug.Print "Solid bodies: " & bodyCount
    Debug.Print "Edge flanges: " & flangeCount

    If Abs(actualX - SMParams.BaseLength) > _
        SMParams.Tolerance Then

        Err.Raise 1406, , "Base length mismatch."

    End If

    If Abs(actualY - SMParams.BaseWidth) > _
        SMParams.Tolerance Then

        Err.Raise 1407, , "Base width mismatch."

    End If

    If Abs(actualZ - expectedZ) > _
        SMParams.Tolerance Then

        Err.Raise 1408, , "Flange envelope mismatch."

    End If

    If bodyCount <> 1 Then
        Err.Raise 1409, , "Invalid solid body count."
    End If

    If flangeCount <> SMParams.ExpectedFlangeCount Then
        Err.Raise 1410, , "Invalid flange count."
    End If

    Debug.Print "BASE LENGTH: PASS"
    Debug.Print "BASE WIDTH: PASS"
    Debug.Print "FLANGE ENVELOPE: PASS"
    Debug.Print "SOLID BODY: PASS"
    Debug.Print "FLANGE COUNT: PASS"
    Debug.Print "STATUS: PASS"
    Debug.Print "================================"

    LoadDefaultSheetMetalParameters

    MsgBox "TEST 025D - PASS"

    Exit Sub

Failed:

    Debug.Print "TEST 025D - FAIL"
    Debug.Print "ERROR: " & Err.Number
    Debug.Print Err.Description

    LoadDefaultSheetMetalParameters

    MsgBox "TEST 025D - FAIL"

End Sub



