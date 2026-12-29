Attribute VB_Name = "modFlatPatternValidation"

Option Explicit

Private Const INCH As Double = 0.0254
Private Const CMD_FLATTEN As Long = 138

' ==========================================
' FLAT PATTERN VALIDATION V1.2
' Compares the measured flat size with the
' size calculated from SMParams
' Engineering Core V0.10
' ==========================================

Public Function ValidateFlatPattern() As Boolean

    On Error GoTo Failed

    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swPart As SldWorks.PartDoc
    Dim swFlat As SldWorks.Feature

    Dim stage As String
    Dim restoreRequired As Boolean
    Dim restored As Boolean
    Dim errorText As String
    Dim flatX As Double
    Dim flatY As Double
    Dim flatZ As Double

    ValidateFlatPattern = False

    Debug.Print "================================"
    Debug.Print "FLAT PATTERN VALIDATION V1.2"
    Debug.Print "================================"

    stage = "Initialize"

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        Err.Raise 1001, , "No active document."
    End If

    If swModel.GetType <> swDocPART Then
        Err.Raise 1002, , "Part document required."
    End If

    Set swPart = swModel
    Set swFlat = FindFlatPattern(swModel)

    If swFlat Is Nothing Then
        Err.Raise 1003, , "Flat pattern not found."
    End If

    Debug.Print "Part: " & swModel.GetTitle
    Debug.Print "Feature: " & swFlat.Name

    If Not IsFlatSuppressed(swFlat) Then
        Err.Raise 1004, , "Start with folded model."
    End If

    stage = "Read folded geometry"

    ReadDimensions swPart, "FOLDED GEOMETRY"

    stage = "Flatten"

    restoreRequired = True

    If Not SetFlatPatternState( _
        swApp, swModel, False) Then

        Err.Raise 1005, , "Flatten failed."

    End If

    Debug.Print "Flatten: PASS"

    stage = "Read flat geometry"

    ReadDimensions swPart, "FLAT GEOMETRY"
    GetBoxInches swPart, flatX, flatY, flatZ
    SMMeasured.FlatX = flatX
    SMMeasured.FlatY = flatY
    SMMeasured.FlatZ = flatZ

    stage = "Refold"

    If Not SetFlatPatternState( _
        swApp, swModel, True) Then

        Err.Raise 1006, , "Refold failed."

    End If

    restoreRequired = False

    Debug.Print "Refold: PASS"

    ' Compared after refold, so a mismatch never
    ' leaves the model in the flattened state.
    stage = "Compare flat size with calculation"

    If Not CheckFlatSize(flatX, flatY, flatZ) Then
        Err.Raise 1007, , "Flat size not verified."
    End If

    swModel.ShowNamedView2 "*Isometric", 7
    swModel.ViewZoomtofit2

    ValidateFlatPattern = True

    Debug.Print "STATUS: PASS"
    Debug.Print "================================"

    Exit Function

Failed:

    errorText = Err.Description

    Debug.Print "FAILED STAGE: " & stage
    Debug.Print "ERROR: " & errorText

    If restoreRequired Then

        On Error Resume Next

        restored = SetFlatPatternState( _
            swApp, swModel, True)

        Debug.Print "Recovery successful: " & restored

        On Error GoTo 0

    End If

    Debug.Print "STATUS: FAIL"
    Debug.Print "================================"

End Function

' ==========================================
' FIND FLAT PATTERN
' ==========================================

Private Function FindFlatPattern( _
    ByVal swModel As SldWorks.ModelDoc2) _
    As SldWorks.Feature

    Dim swFeat As SldWorks.Feature

    Set swFeat = swModel.FirstFeature

    Do While Not swFeat Is Nothing

        If swFeat.GetTypeName2 = "FlatPattern" Then

            Set FindFlatPattern = swFeat
            Exit Function

        End If

        Set swFeat = swFeat.GetNextFeature

    Loop

End Function

' ==========================================
' READ SUPPRESSION STATE
' ==========================================

Private Function IsFlatSuppressed( _
    ByVal swFeat As SldWorks.Feature) As Boolean

    Dim vState As Variant

    vState = swFeat.IsSuppressed2( _
        swThisConfiguration, Empty)

    IsFlatSuppressed = CBool(vState(0))

End Function

' ==========================================
' CONTROL FLAT PATTERN STATE
' ==========================================

Private Function SetFlatPatternState( _
    ByVal swApp As SldWorks.SldWorks, _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal targetSuppressed As Boolean) As Boolean

    Dim swFlat As SldWorks.Feature
    Dim activeModel As SldWorks.ModelDoc2

    Dim status As Boolean
    Dim rebuildOK As Boolean
    Dim initialState As Boolean
    Dim finalState As Boolean

    SetFlatPatternState = False

    Debug.Print "------------------------------"
    Debug.Print "FLAT PATTERN STATE CONTROL"
    Debug.Print "Target suppressed: " & targetSuppressed

    Set activeModel = swApp.ActiveDoc

    If activeModel Is Nothing Then
        Debug.Print "ERROR: No active document."
        Exit Function
    End If

    If Not (activeModel Is swModel) Then
        Debug.Print "ERROR: Active document changed."
        Exit Function
    End If

    Set swFlat = FindFlatPattern(swModel)

    If swFlat Is Nothing Then
        Debug.Print "ERROR: Feature not found."
        Exit Function
    End If

    initialState = IsFlatSuppressed(swFlat)

    Debug.Print "Feature: " & swFlat.Name
    Debug.Print "Initial suppressed: " & initialState

    If initialState = targetSuppressed Then

        Debug.Print "Target state already active."

        SetFlatPatternState = _
            swModel.ForceRebuild3(False)

        Exit Function

    End If

    swModel.ClearSelection2 True

    DoEvents

    status = swApp.RunCommand(CMD_FLATTEN, "")

    Debug.Print "RunCommand result: " & status

    DoEvents

    rebuildOK = swModel.ForceRebuild3(False)

    Debug.Print "Rebuild result: " & rebuildOK

    DoEvents

    finalState = IsFlatSuppressed(swFlat)

    Debug.Print "Final suppressed: " & finalState

    If status And rebuildOK And _
        (finalState = targetSuppressed) Then

        SetFlatPatternState = True

        Debug.Print "STATE CONTROL: PASS"

    Else

        Debug.Print "STATE CONTROL: FAIL"

    End If

    Debug.Print "------------------------------"

End Function

' ==========================================
' READ GEOMETRY DIMENSIONS
' ==========================================

Private Sub ReadDimensions( _
    ByVal swPart As SldWorks.PartDoc, _
    ByVal title As String)

    Dim vBox As Variant

    vBox = swPart.GetPartBox(True)

    Debug.Print "--------------------------------"
    Debug.Print title
    Debug.Print "--------------------------------"

    Debug.Print "X: " & _
        Format((vBox(3) - vBox(0)) / INCH, "0.0000") & " in"

    Debug.Print "Y: " & _
        Format((vBox(4) - vBox(1)) / INCH, "0.0000") & " in"

    Debug.Print "Z: " & _
        Format((vBox(5) - vBox(2)) / INCH, "0.0000") & " in"

End Sub

' ==========================================
' STANDALONE TEST ENTRY
' ==========================================

Public Sub TEST_024E()

    If ValidateFlatPattern() Then

        MsgBox "TEST 024E FINAL - PASS"

    Else

        MsgBox "TEST 024E FINAL - FAIL" & vbCrLf & _
            "Check Immediate Window and model state."

    End If

End Sub

' ==========================================
' READ BOUNDING BOX IN INCHES
' ==========================================
Private Sub GetBoxInches( _
    ByVal swPart As SldWorks.PartDoc, _
    ByRef sizeX As Double, _
    ByRef sizeY As Double, _
    ByRef sizeZ As Double)

    Dim vBox As Variant

    vBox = swPart.GetPartBox(True)

    sizeX = Abs(vBox(3) - vBox(0)) / INCH
    sizeY = Abs(vBox(4) - vBox(1)) / INCH
    sizeZ = Abs(vBox(5) - vBox(2)) / INCH
End Sub

' ==========================================
' EXPECTED FLAT WIDTH (ONE 90 DEG FLANGE)
' Flange length is measured from the inner
' virtual sharp, position is material inside.
' ==========================================
Private Function ExpectedFlatWidth() As Double
    Dim bendAllowance As Double
    Dim bendDeduction As Double

    With SMParams
        bendAllowance = DegreeToRadian(.BendAngle) * _
            (.insideRadius + .KFactor * .thickness)

        bendDeduction = _
            2# * (.insideRadius + .thickness) - _
            bendAllowance

        ExpectedFlatWidth = .BaseWidth + _
            (.FlangeLength + .thickness) - _
            bendDeduction
    End With

    Debug.Print "Bend allowance: " & _
        Format(bendAllowance, "0.0000") & " in"
    Debug.Print "Bend deduction: " & _
        Format(bendDeduction, "0.0000") & " in"
End Function

' ==========================================
' COMPARE MEASURED AND EXPECTED FLAT SIZE
' ==========================================
Private Function CheckFlatSize( _
    ByVal flatX As Double, _
    ByVal flatY As Double, _
    ByVal flatZ As Double) As Boolean

    Dim expectedY As Double
    Dim okX As Boolean
    Dim okY As Boolean
    Dim okZ As Boolean

    CheckFlatSize = False

    If Not ValidateEngineeringParameters() Then
        Debug.Print "Flat size: NOT VERIFIED (invalid parameters)"
        Exit Function
    End If

    If Abs(SMParams.BendAngle - 90#) > 0.000001 Or _
        SMParams.ExpectedFlangeCount <> 1 Then
        Debug.Print "Flat size: NOT VERIFIED " & _
            "(only one 90 deg flange is supported)"
        Exit Function
    End If

    expectedY = ExpectedFlatWidth()
    SMMeasured.ExpectedFlatY = expectedY

    okX = Abs(flatX - SMParams.BaseLength) <= SMParams.Tolerance
    okY = Abs(flatY - expectedY) <= SMParams.Tolerance
    okZ = Abs(flatZ - SMParams.thickness) <= SMParams.Tolerance

    Debug.Print "Flat X expected/actual: " & _
        Format(SMParams.BaseLength, "0.00000") & " / " & _
        Format(flatX, "0.00000") & " " & IIf(okX, "PASS", "FAIL")
    Debug.Print "Flat Y expected/actual: " & _
        Format(expectedY, "0.00000") & " / " & _
        Format(flatY, "0.00000") & " " & IIf(okY, "PASS", "FAIL")
    Debug.Print "Flat Z expected/actual: " & _
        Format(SMParams.thickness, "0.00000") & " / " & _
        Format(flatZ, "0.00000") & " " & IIf(okZ, "PASS", "FAIL")

    CheckFlatSize = okX And okY And okZ
End Function

' ==========================================
' FLATTEN, MEASURE AND REFOLD (ANY PART)
' ==========================================
Public Function MeasureFlatPattern( _
    ByVal swApp As Object, _
    ByRef sizeX As Double, _
    ByRef sizeY As Double, _
    ByRef sizeZ As Double) As Boolean

    Dim swModel As SldWorks.ModelDoc2
    Dim swPart As SldWorks.PartDoc
    Dim flatOK As Boolean

    Set swModel = swApp.ActiveDoc
    Set swPart = swModel

    flatOK = SetFlatPatternState(swApp, swModel, False)
    If flatOK Then GetBoxInches swPart, sizeX, sizeY, sizeZ

    ' Always refold, even after a failed flatten
    MeasureFlatPattern = _
        SetFlatPatternState(swApp, swModel, True) And flatOK
End Function

Public Function FlattenPart(ByVal swApp As Object) As Boolean
    FlattenPart = SetFlatPatternState(swApp, swApp.ActiveDoc, False)
End Function

Public Function RefoldPart(ByVal swApp As Object) As Boolean
    RefoldPart = SetFlatPatternState(swApp, swApp.ActiveDoc, True)
End Function

' ==========================================
' TEST 025G - VALIDATORS MUST REJECT
' WRONG DIMENSIONS
' ==========================================
Public Sub TEST_025G()
    On Error GoTo Failed

    Dim stage As String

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

    stage = "Correct parameters accepted"
    If Not RunSheetMetalEngine() Then
        Err.Raise 1701, , "Engine rejected a correct part."
    End If

    ' The part stays the same; only the expectation changes.
    stage = "Wrong flange length rejected"
    SMParams.FlangeLength = 2.1
    If ValidateSheetMetal() Then
        Err.Raise 1702, , "Folded check accepted wrong flange length."
    End If
    If ValidateFlatPattern() Then
        Err.Raise 1703, , "Flat check accepted wrong flange length."
    End If
    SMParams.FlangeLength = 2#

    stage = "Wrong base width rejected"
    SMParams.BaseWidth = 6.1
    If ValidateSheetMetal() Then
        Err.Raise 1704, , "Folded check accepted wrong base width."
    End If
    SMParams.BaseWidth = 6#

    stage = "Wrong K-factor rejected"
    SMParams.KFactor = 0.4
    If ValidateFlatPattern() Then
        Err.Raise 1705, , "Flat check accepted wrong K-factor."
    End If
    SMParams.KFactor = 0.44

    stage = "Restored parameters accepted"
    If Not ValidateSheetMetal() Then
        Err.Raise 1706, , "Folded check failed after restore."
    End If
    If Not ValidateFlatPattern() Then
        Err.Raise 1707, , "Flat check failed after restore."
    End If

    LoadDefaultSheetMetalParameters
    Debug.Print "TEST 025G - PASS"
    MsgBox "TEST 025G - PASS"
    Exit Sub

Failed:
    Debug.Print "TEST 025G - FAIL"
    Debug.Print "FAILED STAGE: " & stage
    Debug.Print "ERROR: " & Err.Number & " " & Err.Description
    LoadDefaultSheetMetalParameters
    MsgBox "TEST 025G - FAIL" & vbCrLf & "Stage: " & stage
End Sub
