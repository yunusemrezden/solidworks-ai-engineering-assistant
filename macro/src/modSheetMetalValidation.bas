Attribute VB_Name = "modSheetMetalValidation"

Option Explicit

Public Function ValidateSheetMetal() As Boolean

    On Error GoTo ErrorHandler

ValidateSheetMetal = False

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swPart As SldWorks.PartDoc
    Dim swFeat As SldWorks.Feature

    Dim swSMData As Object
    Dim swCBA As Object

    Dim vBodies As Variant

    Dim thickness As Double
    Dim insideRadius As Double
    Dim OutsideRadius As Double
    Dim KFactor As Double

    Dim bodyCount As Long
    Dim flangeCount As Long

    Dim foundSheetMetal As Boolean
    Dim stage As String

    Const INCH As Double = 0.0254
    Dim EXPECTED_T As Double
Dim EXPECTED_K As Double
Dim TOL As Double

stage = "Load engineering parameters"

If SMParams.thickness = 0 Then
    LoadDefaultSheetMetalParameters
End If

If Not ValidateEngineeringParameters() Then
    Err.Raise 1501, , "Invalid engineering parameters."
End If

EXPECTED_T = SMParams.thickness
EXPECTED_K = SMParams.KFactor
TOL = SMParams.Tolerance
    Debug.Print "================================"
    Debug.Print "DYNAMIC GEOMETRY VALIDATION V1.1"
    Debug.Print "================================"

    ' 01 - Active document

    stage = "Get active document"

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        Debug.Print "No active document."
        Exit Function
    End If

    If swModel.GetType <> swDocPART Then
        Debug.Print "Active document must be a part."
        Exit Function
    End If

    Set swPart = swModel

    Debug.Print "Part: " & swModel.GetTitle

    ' 02 - Count solid bodies

    stage = "Read solid bodies"

    vBodies = swPart.GetBodies2(swSolidBody, False)

    If Not IsEmpty(vBodies) Then
        bodyCount = UBound(vBodies) - _
                    LBound(vBodies) + 1
    End If

    Debug.Print "Solid body count: " & bodyCount

    ' 03 - Read feature tree

    stage = "Read feature tree"

    Set swFeat = swModel.FirstFeature

    Do While Not swFeat Is Nothing

        Debug.Print "Feature: " & swFeat.Name & _
                    " | Type: " & swFeat.GetTypeName2

        Select Case swFeat.GetTypeName2

            Case "SheetMetal"

                stage = "Read sheet metal definition"

                Set swSMData = swFeat.GetDefinition

                If Not swSMData Is Nothing Then

                    thickness = swSMData.thickness / INCH
                    insideRadius = swSMData.BendRadius / INCH

                    OutsideRadius = insideRadius + thickness

                    foundSheetMetal = True

                    stage = "Read bend allowance"

                    Set swCBA = _
                        swSMData.GetCustomBendAllowance

                    If Not swCBA Is Nothing Then
                        KFactor = swCBA.KFactor
                        Debug.Print "Allowance type: " & swCBA.Type
                    Else
                        Debug.Print "Bend allowance unavailable."
                        Exit Function
                    End If

                End If

            Case "EdgeFlange"

                flangeCount = flangeCount + 1

        End Select

        Set swFeat = swFeat.GetNextFeature

    Loop

    If Not foundSheetMetal Then
        Debug.Print "Sheet metal definition not found."
        Exit Function
    End If

    ' 04 - Actual model parameters

    Debug.Print "--------------------------------"
    Debug.Print "ACTUAL CAD PARAMETERS"
    Debug.Print "--------------------------------"

    Debug.Print "Thickness: " & _
        Format(thickness, "0.00000") & " in"

    Debug.Print "Default inside radius: " & _
        Format(insideRadius, "0.00000") & " in"

    Debug.Print "Calculated outside radius: " & _
        Format(OutsideRadius, "0.00000") & " in"

    Debug.Print "K-Factor: " & _
        Format(KFactor, "0.000")

    Debug.Print "Edge flange feature count: " & flangeCount

    SMMeasured.thickness = thickness
    SMMeasured.insideRadius = insideRadius
    SMMeasured.KFactor = KFactor

    ' 05 - Validation

    stage = "Validate parameters"

    Dim thicknessOK As Boolean
    Dim radiusOK As Boolean
    Dim kFactorOK As Boolean
    Dim bodyOK As Boolean
    Dim flangeOK As Boolean
    Dim envelopeOK As Boolean
    Dim angleOK As Boolean

    thicknessOK = _
        Abs(thickness - EXPECTED_T) <= TOL

    radiusOK = _
    Abs(insideRadius - SMParams.insideRadius) <= TOL And _
    Abs(OutsideRadius - SMParams.OutsideRadius) <= TOL

    kFactorOK = _
    Abs(KFactor - EXPECTED_K) <= 0.0001

    bodyOK = (bodyCount = 1)

    flangeOK = _
    (flangeCount = SMParams.ExpectedFlangeCount)

    Debug.Print "--------------------------------"
    Debug.Print "VALIDATION RESULTS"
    Debug.Print "--------------------------------"

    Debug.Print "Thickness: " & IIf(thicknessOK, "PASS", "FAIL")
    Debug.Print "Radius rule: " & IIf(radiusOK, "PASS", "FAIL")
    Debug.Print "K-Factor: " & IIf(kFactorOK, "PASS", "FAIL")
    Debug.Print "Solid body: " & IIf(bodyOK, "PASS", "FAIL")
    Debug.Print "Flange count: " & IIf(flangeOK, "PASS", "FAIL")

    stage = "Validate folded envelope"
    envelopeOK = CheckFoldedEnvelope(swPart)

    stage = "Validate bend angle"
    angleOK = CheckBendAngle(vBodies)

    Debug.Print "Folded envelope: " & IIf(envelopeOK, "PASS", "FAIL")
    Debug.Print "Bend angle: " & IIf(angleOK, "PASS", "FAIL")

    If thicknessOK And radiusOK And _
   kFactorOK And bodyOK And flangeOK And _
   envelopeOK And angleOK Then

    ValidateSheetMetal = True
    Debug.Print "STATUS: PASS"

Else

    ValidateSheetMetal = False
    Debug.Print "STATUS: FAIL"

End If

    Debug.Print "================================"

    Exit Function

ErrorHandler:

    Debug.Print "FAILED STAGE: " & stage
    Debug.Print "ERROR: " & Err.Number
    Debug.Print Err.Description

    Debug.Print "Stage: " & stage & vbCrLf & _
        "ERROR " & Err.Number & ": " & _
        Err.Description

End Function

Public Sub TEST_024D()

    If ValidateSheetMetal() Then
        MsgBox "TEST 024D - PASS"
    Else
        MsgBox "TEST 024D - FAIL"
    End If

End Sub



' ==========================================
' TEST 025E - DYNAMIC GEOMETRY VALIDATION
' ==========================================

Public Sub TEST_025E()

    On Error GoTo Failed

    Dim stage As String

    stage = "Load engineering parameters"

    LoadDefaultSheetMetalParameters

    With SMParams

        .BaseLength = 10#
        .BaseWidth = 6#

        .thickness = 0.0625
        .insideRadius = .thickness
        .OutsideRadius = .insideRadius + .thickness

        .FlangeLength = 2#
        .BendAngle = 90#
        .ExpectedFlangeCount = 1

    End With

    PrintEngineeringParameters

    stage = "Validate engineering parameters"

    If Not ValidateEngineeringParameters() Then
        Err.Raise 1502, , "Invalid parameters."
    End If

    stage = "Build base flange"

    If Not BuildSheetMetalBase() Then
        Err.Raise 1503, , "Base flange failed."
    End If

    stage = "Detect target edge"

    If Not DetectTargetEdge() Then
        Err.Raise 1504, , "Edge detection failed."
    End If

    stage = "Build edge flange"

    If Not BuildEdgeFlange() Then
        Err.Raise 1505, , "Edge flange failed."
    End If

    stage = "Dynamic geometry validation"

    If Not ValidateSheetMetal() Then
        Err.Raise 1506, , "Geometry validation failed."
    End If

    ' Negative validation test

    stage = "Negative validation test"

    Debug.Print "================================"
    Debug.Print "NEGATIVE VALIDATION TEST"
    Debug.Print "================================"

    SMParams.thickness = 0.1046
    SMParams.insideRadius = SMParams.thickness
    SMParams.OutsideRadius = _
        SMParams.insideRadius + SMParams.thickness

    If ValidateSheetMetal() Then

        Err.Raise 1507, , _
            "Validator accepted incorrect parameters."

    End If

    Debug.Print "Incorrect parameters rejected: PASS"

    ' Restore correct parameters

    SMParams.thickness = 0.0625
    SMParams.insideRadius = SMParams.thickness
    SMParams.OutsideRadius = _
        SMParams.insideRadius + SMParams.thickness

    stage = "Final validation"

    If Not ValidateSheetMetal() Then
        Err.Raise 1508, , "Final validation failed."
    End If

    Debug.Print "================================"
    Debug.Print "TEST 025E - FINAL RESULT"
    Debug.Print "================================"
    Debug.Print "Positive validation: PASS"
    Debug.Print "Negative validation: PASS"
    Debug.Print "Parameter restoration: PASS"
    Debug.Print "STATUS: PASS"
    Debug.Print "================================"

    LoadDefaultSheetMetalParameters

    MsgBox "TEST 025E - PASS"

    Exit Sub

Failed:

    Debug.Print "TEST 025E - FAIL"
    Debug.Print "FAILED STAGE: " & stage
    Debug.Print "ERROR: " & Err.Number
    Debug.Print Err.Description

    LoadDefaultSheetMetalParameters

    MsgBox "TEST 025E - FAIL"

End Sub

' ==========================================
' FOLDED ENVELOPE (ONE 90 DEG FLANGE)
' ==========================================
Private Function CheckFoldedEnvelope( _
    ByVal swPart As SldWorks.PartDoc) As Boolean

    Dim vBox As Variant
    Dim actualX As Double
    Dim actualY As Double
    Dim actualZ As Double
    Dim expectedZ As Double
    Dim okX As Boolean
    Dim okY As Boolean
    Dim okZ As Boolean

    CheckFoldedEnvelope = False

    If Abs(SMParams.BendAngle - 90#) > 0.000001 Or _
        SMParams.ExpectedFlangeCount <> 1 Then
        Debug.Print "Folded envelope: NOT VERIFIED " & _
            "(only one 90 deg flange is supported)"
        Exit Function
    End If

    vBox = swPart.GetPartBox(True)

    If Not IsArray(vBox) Then
        Debug.Print "Bounding box unavailable."
        Exit Function
    End If

    actualX = MeterToInch(Abs(vBox(3) - vBox(0)))
    actualY = MeterToInch(Abs(vBox(4) - vBox(1)))
    actualZ = MeterToInch(Abs(vBox(5) - vBox(2)))
    expectedZ = SMParams.FlangeLength + SMParams.thickness

    SMMeasured.FoldedX = actualX
    SMMeasured.FoldedY = actualY
    SMMeasured.FoldedZ = actualZ

    okX = Abs(actualX - SMParams.BaseLength) <= SMParams.Tolerance
    okY = Abs(actualY - SMParams.BaseWidth) <= SMParams.Tolerance
    okZ = Abs(actualZ - expectedZ) <= SMParams.Tolerance

    Debug.Print "Folded X expected/actual: " & _
        Format(SMParams.BaseLength, "0.00000") & " / " & _
        Format(actualX, "0.00000") & " " & IIf(okX, "PASS", "FAIL")
    Debug.Print "Folded Y expected/actual: " & _
        Format(SMParams.BaseWidth, "0.00000") & " / " & _
        Format(actualY, "0.00000") & " " & IIf(okY, "PASS", "FAIL")
    Debug.Print "Folded Z expected/actual: " & _
        Format(expectedZ, "0.00000") & " / " & _
        Format(actualZ, "0.00000") & " " & IIf(okZ, "PASS", "FAIL")

    CheckFoldedEnvelope = okX And okY And okZ
End Function

' ==========================================
' BEND ANGLE FROM THE INNER BEND FACE
' angle = face area / (inside radius * length)
' Requires a bend along the full base length.
' ==========================================
Private Function CheckBendAngle( _
    ByVal vBodies As Variant) As Boolean

    Dim swBody As SldWorks.Body2
    Dim swFace As SldWorks.Face2
    Dim swSurf As SldWorks.Surface
    Dim vFaces As Variant
    Dim vCyl As Variant
    Dim i As Long
    Dim j As Long
    Dim matchCount As Long
    Dim radiusM As Double
    Dim lengthM As Double
    Dim actualAngle As Double

    Const ANGLE_TOL As Double = 0.01

    CheckBendAngle = False

    If Not IsArray(vBodies) Then Exit Function

    radiusM = InchToMeter(SMParams.insideRadius)
    lengthM = InchToMeter(SMParams.BaseLength)

    For i = LBound(vBodies) To UBound(vBodies)
        Set swBody = vBodies(i)
        vFaces = swBody.GetFaces

        If IsArray(vFaces) Then
            For j = LBound(vFaces) To UBound(vFaces)
                Set swFace = vFaces(j)
                Set swSurf = swFace.GetSurface

                If swSurf.IsCylinder Then
                    vCyl = swSurf.CylinderParams

                    ' vCyl(3) = X part of axis, vCyl(6) = radius
                    If Abs(Abs(vCyl(3)) - 1#) < 0.000001 And _
                        Abs(vCyl(6) - radiusM) <= _
                        InchToMeter(SMParams.Tolerance) Then

                        matchCount = matchCount + 1
                        actualAngle = swFace.GetArea / _
                            (radiusM * lengthM) * 180# / SM_PI
                    End If
                End If
            Next j
        End If
    Next i

    Debug.Print "Inner bend faces found: " & matchCount

    If matchCount <> 1 Then Exit Function

    SMMeasured.BendAngle = actualAngle

    Debug.Print "Bend angle expected/actual: " & _
        Format(SMParams.BendAngle, "0.000") & " / " & _
        Format(actualAngle, "0.000") & " deg"

    CheckBendAngle = _
        Abs(actualAngle - SMParams.BendAngle) <= ANGLE_TOL
End Function
