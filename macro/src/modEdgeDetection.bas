Attribute VB_Name = "modEdgeDetection"

Option Explicit

Public Function DetectTargetEdge() As Boolean

    On Error GoTo ErrorHandler

    DetectTargetEdge = False

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swPart As SldWorks.PartDoc

    Dim swBody As SldWorks.Body2
    Dim swEdge As SldWorks.Edge
    Dim bestEdge As SldWorks.Edge
    Dim swEntity As SldWorks.Entity

    Dim swCurve As SldWorks.Curve
    Dim swStart As SldWorks.Vertex
    Dim swEnd As SldWorks.Vertex

    Dim vBodies As Variant
    Dim vEdges As Variant
    Dim p1 As Variant
    Dim p2 As Variant

    Dim i As Long
    Dim j As Long
    Dim status As Boolean

    Const INCH As Double = 0.0254
    Dim TARGET_LENGTH As Double
    Const Tolerance As Double = 0.001

    Dim targetM As Double
    Dim toleranceM As Double

    If SMParams.thickness = 0 Then
    LoadDefaultSheetMetalParameters
End If

If Not ValidateEngineeringParameters() Then
    Err.Raise 1301, , "Invalid engineering parameters."
End If

TARGET_LENGTH = SMParams.BaseLength

targetM = TARGET_LENGTH * INCH
    toleranceM = Tolerance * INCH

    Dim dx As Double
    Dim dy As Double
    Dim dz As Double

    Dim edgeLength As Double
    Dim midY As Double
    Dim midZ As Double

    Dim bestY As Double
    Dim bestZ As Double

    Dim candidateCount As Long
    Dim stage As String

    bestY = -1E+30
    bestZ = -1E+30

    Debug.Print "=========================="
    Debug.Print "PARAMETRIC EDGE DETECTION V1.0"
Debug.Print "Target length: " & TARGET_LENGTH & " in"
    Debug.Print "=========================="

    ' 01 - Get active part

    stage = "Get active part"

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        Err.Raise 1001, , "No active document."
    End If

    If swModel.GetType <> swDocPART Then
        Err.Raise 1002, , "Part document required."
    End If

    Set swPart = swModel

    swModel.ClearSelection2 True

    ' 02 - Read solid bodies

    stage = "Read solid bodies"

    vBodies = swPart.GetBodies2(swSolidBody, False)

    If IsEmpty(vBodies) Then
        Err.Raise 1003, , "No solid body found."
    End If

    ' 03 - Analyze edges

    stage = "Analyze edges"

    For i = LBound(vBodies) To UBound(vBodies)

        Set swBody = vBodies(i)

        vEdges = swBody.GetEdges

        If Not IsEmpty(vEdges) Then

            For j = LBound(vEdges) To UBound(vEdges)

                Set swEdge = vEdges(j)
                Set swCurve = swEdge.GetCurve

                If Not swCurve Is Nothing Then

                    If swCurve.IsLine Then

                        Set swStart = swEdge.GetStartVertex
                        Set swEnd = swEdge.GetEndVertex

                        If Not swStart Is Nothing _
                            And Not swEnd Is Nothing Then

                            p1 = swStart.GetPoint
                            p2 = swEnd.GetPoint

                            dx = p2(0) - p1(0)
                            dy = p2(1) - p1(1)
                            dz = p2(2) - p1(2)

                            edgeLength = Sqr( _
                                dx * dx + _
                                dy * dy + _
                                dz * dz)

                            If Abs(edgeLength - targetM) _
                                <= toleranceM Then

                                If Abs(dy) <= toleranceM _
                                    And Abs(dz) <= toleranceM Then

                                    candidateCount = _
                                        candidateCount + 1

                                    midY = (p1(1) + p2(1)) / 2#
                                    midZ = (p1(2) + p2(2)) / 2#

                                    Debug.Print _
                                        "Candidate: " & candidateCount

                                    Debug.Print _
                                        "Length: " & _
                                        Format(edgeLength / INCH, "0.0000")

                                    Debug.Print "Y: " & midY / INCH
                                    Debug.Print "Z: " & midZ / INCH

                                    If midY > bestY + toleranceM Then

                                        Set bestEdge = swEdge
                                        bestY = midY
                                        bestZ = midZ

                                    ElseIf Abs(midY - bestY) _
                                        <= toleranceM Then

                                        If midZ > bestZ Then

                                            Set bestEdge = swEdge
                                            bestY = midY
                                            bestZ = midZ

                                        End If

                                    End If

                                End If

                            End If

                        End If

                    End If

                End If

            Next j

        End If

    Next i

    ' 04 - Select best edge

       stage = "Select best edge"

    If bestEdge Is Nothing Then
        Err.Raise 1004, , "Suitable edge not found."
    End If

    swModel.ClearSelection2 True

    Set swEntity = bestEdge

    status = swEntity.Select4(False, Nothing)

    DoEvents

    Debug.Print "Select4 result: " & status

    Debug.Print "Selection count: " & _
        swModel.SelectionManager.GetSelectedObjectCount2(-1)

    If swModel.SelectionManager. _
        GetSelectedObjectCount2(-1) <> 1 Then

        Err.Raise 1005, , "Edge selection count invalid."

    End If

    If swModel.SelectionManager. _
        GetSelectedObjectType3(1, -1) <> swSelEDGES Then

        Err.Raise 1006, , "Selected object is not an edge."

    End If

    Debug.Print "--------------------------"
    Debug.Print "Candidates: " & candidateCount
    Debug.Print "Selected Y: " & bestY / INCH
    Debug.Print "Selected Z: " & bestZ / INCH
    Debug.Print "STATUS: EDGE SELECTED"
    Debug.Print "--------------------------"

    DetectTargetEdge = True

    Exit Function
ErrorHandler:

    Debug.Print "FAILED STAGE: " & stage
    Debug.Print "ERROR: " & Err.Number
    Debug.Print Err.Description

    DetectTargetEdge = False

End Function

' =====================================
' STANDALONE TEST
' =====================================

Public Sub TEST_024C()

    If DetectTargetEdge() Then

        MsgBox "TEST 024C - EDGE DETECTED"

    Else

        MsgBox "TEST 024C - FAIL"

    End If

End Sub


' ==========================================
' TEST 025C - PARAMETRIC EDGE DETECTION
' ==========================================

Public Sub TEST_025C()

    On Error GoTo Failed

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swEdge As SldWorks.Edge
    Dim swStart As SldWorks.Vertex
    Dim swEnd As SldWorks.Vertex

    Dim p1 As Variant
    Dim p2 As Variant

    Dim dx As Double
    Dim dy As Double
    Dim dz As Double

    Dim actualLength As Double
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

    End With

    PrintEngineeringParameters

    ' 01 - Create parametric base

    If Not BuildSheetMetalBase() Then
        Err.Raise 1302, , "Base creation failed."
    End If

    ' 02 - Detect target edge

    If Not DetectTargetEdge() Then
        Err.Raise 1303, , "Edge detection failed."
    End If

    ' 03 - Read selected edge

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel.SelectionManager. _
        GetSelectedObjectCount2(-1) <> 1 Then

        Err.Raise 1304, , "Invalid selection count."

    End If

    If swModel.SelectionManager. _
        GetSelectedObjectType3(1, -1) <> swSelEDGES Then

        Err.Raise 1305, , "Selected object is not an edge."

    End If

    Set swEdge = swModel.SelectionManager. _
        GetSelectedObject6(1, -1)

    Set swStart = swEdge.GetStartVertex
    Set swEnd = swEdge.GetEndVertex

    If swStart Is Nothing Or swEnd Is Nothing Then
        Err.Raise 1306, , "Invalid edge vertices."
    End If

    p1 = swStart.GetPoint
    p2 = swEnd.GetPoint

    dx = p2(0) - p1(0)
    dy = p2(1) - p1(1)
    dz = p2(2) - p1(2)

    actualLength = MeterToInch( _
        Sqr(dx * dx + dy * dy + dz * dz))

    actualY = MeterToInch((p1(1) + p2(1)) / 2#)
    actualZ = MeterToInch((p1(2) + p2(2)) / 2#)

    ' 04 - Validate selected geometry

    Debug.Print "================================"
    Debug.Print "TEST 025C - EDGE VALIDATION"
    Debug.Print "================================"

    Debug.Print "Expected length: " & SMParams.BaseLength
    Debug.Print "Actual length: " & actualLength

    Debug.Print "Expected Y: " & SMParams.BaseWidth
    Debug.Print "Actual Y: " & actualY

    Debug.Print "Expected Z: 0"
    Debug.Print "Actual Z: " & actualZ

    If Abs(actualLength - SMParams.BaseLength) > _
        SMParams.Tolerance Then

        Err.Raise 1307, , "Edge length mismatch."

    End If

    If Abs(actualY - SMParams.BaseWidth) > _
        SMParams.Tolerance Then

        Err.Raise 1308, , "Edge Y position mismatch."

    End If

    If Abs(actualZ) > SMParams.Tolerance Then

        Err.Raise 1309, , "Edge Z position mismatch."

    End If

    If Abs(MeterToInch(dy)) > SMParams.Tolerance Or _
       Abs(MeterToInch(dz)) > SMParams.Tolerance Then

        Err.Raise 1310, , "Edge alignment mismatch."

    End If

    Debug.Print "EDGE LENGTH: PASS"
    Debug.Print "EDGE POSITION Y: PASS"
    Debug.Print "EDGE POSITION Z: PASS"
    Debug.Print "EDGE ALIGNMENT: PASS"
    Debug.Print "STATUS: PASS"
    Debug.Print "================================"

    LoadDefaultSheetMetalParameters

    MsgBox "TEST 025C - PASS"

    Exit Sub

Failed:

    Debug.Print "TEST 025C - FAIL"
    Debug.Print "ERROR: " & Err.Number
    Debug.Print Err.Description

    LoadDefaultSheetMetalParameters

    MsgBox "TEST 025C - FAIL"

End Sub

