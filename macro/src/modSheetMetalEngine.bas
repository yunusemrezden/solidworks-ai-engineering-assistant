Attribute VB_Name = "modSheetMetalEngine"

Option Explicit

' =====================================
' LEGACY ENGINE TEST
' =====================================

Public Sub TEST_024F()

    LoadDefaultSheetMetalParameters

    If RunSheetMetalEngine() Then

        MsgBox "TEST 024F - ENGINE PASS"

    Else

        MsgBox "TEST 024F - ENGINE FAIL" & vbCrLf & _
               "Check Immediate Window."

    End If

End Sub

' =====================================
' PARAMETRIC SHEET METAL ENGINE V2.0
' =====================================

Public Function RunSheetMetalEngine() As Boolean

    On Error GoTo Failed

    Dim stage As String
    Dim startTime As Double
    Dim elapsedTime As Double

    startTime = Timer

    RunSheetMetalEngine = False

    Debug.Print "================================"
    Debug.Print "PARAMETRIC SHEET METAL ENGINE V2.0"
    Debug.Print "================================"

    ' 00 - Parameter validation

    stage = "Validate engineering parameters"

    PrintEngineeringParameters

    If Not ValidateEngineeringParameters() Then
        GoTo Failed
    End If

    Debug.Print "ENGINEERING PARAMETERS: PASS"

    ' 01 - Base flange

    stage = "Build base flange"

    If Not BuildSheetMetalBase() Then
        GoTo Failed
    End If

    Debug.Print "BASE FLANGE: PASS"

    ' 02 - Edge detection

    stage = "Detect target edge"

    If Not DetectTargetEdge() Then
        GoTo Failed
    End If

    Debug.Print "EDGE DETECTION: PASS"

    ' 03 - Edge flange

    stage = "Build edge flange"

    If Not BuildEdgeFlange() Then
        GoTo Failed
    End If

    Debug.Print "EDGE FLANGE: PASS"

    ' 04 - Geometry validation

    stage = "Validate sheet metal"

    If Not ValidateSheetMetal() Then
        GoTo Failed
    End If

    Debug.Print "GEOMETRY VALIDATION: PASS"

    ' 05 - Flat pattern validation

    stage = "Validate flat pattern"

    If Not ValidateFlatPattern() Then
        GoTo Failed
    End If

    Debug.Print "FLAT PATTERN: PASS"

    ' 06 - Final result

    elapsedTime = Timer - startTime

    If elapsedTime < 0# Then
        elapsedTime = elapsedTime + 86400#
    End If

    RunSheetMetalEngine = True

    Debug.Print "--------------------------------"
    Debug.Print "ENGINE STATUS: PASS"
    Debug.Print "Execution time: " & _
        Format(elapsedTime, "0.00") & " sec"
    Debug.Print "================================"

    Exit Function

Failed:

    Debug.Print "--------------------------------"
    Debug.Print "FAILED STAGE: " & stage

    If Err.Number <> 0 Then

        Debug.Print "ERROR: " & Err.Number
        Debug.Print Err.Description

    End If

    Debug.Print "ENGINE STATUS: FAIL"
    Debug.Print "================================"

    RunSheetMetalEngine = False

End Function

' =====================================
' TEST 025F - PARAMETRIC INTEGRATION
' =====================================

Public Sub TEST_025F()

    LoadDefaultSheetMetalParameters

    With SMParams

        .BaseLength = 10#
        .BaseWidth = 6#
        .thickness = 0.0625

        .insideRadius = .thickness
        .OutsideRadius = 2# * .thickness

        .KFactor = 0.44

        .FlangeLength = 2#
        .BendAngle = 90#

        .ExpectedFlangeCount = 1

    End With

    Debug.Print "================================"
    Debug.Print "TEST 025F - PARAMETRIC INTEGRATION"
    Debug.Print "================================"

    If RunSheetMetalEngine() Then

        MsgBox "TEST 025F - ENGINE PASS"

    Else

        MsgBox "TEST 025F - ENGINE FAIL" & vbCrLf & _
               "Check Immediate Window."

    End If

End Sub


