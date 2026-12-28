Attribute VB_Name = "modEngineeringParameters"

Option Explicit

' ==========================================
' ENGINEERING PARAMETERS V1.0
' TEST 025A
' ==========================================

Public Const SM_INCH As Double = 0.0254
Public Const SM_PI As Double = 3.14159265358979

Public Type SheetMetalParameters

    BaseLength As Double
    BaseWidth As Double

    thickness As Double
    insideRadius As Double
    OutsideRadius As Double

    KFactor As Double

    FlangeLength As Double
    BendAngle As Double

    Tolerance As Double
    ExpectedFlangeCount As Long

End Type

Public SMParams As SheetMetalParameters

' Values read back from the CAD model (inch, degree)
Public Type SheetMetalMeasurements
    FoldedX As Double
    FoldedY As Double
    FoldedZ As Double
    FlatX As Double
    FlatY As Double
    FlatZ As Double
    ExpectedFlatY As Double
    thickness As Double
    insideRadius As Double
    KFactor As Double
    BendAngle As Double
End Type

Public SMMeasured As SheetMetalMeasurements

' ==========================================
' LOAD DEFAULT PARAMETERS
' ==========================================

Public Sub LoadDefaultSheetMetalParameters()

    With SMParams

        .BaseLength = 4#
        .BaseWidth = 2#

        .thickness = 0.1046

        .insideRadius = .thickness
        .OutsideRadius = .insideRadius + .thickness

        .KFactor = 0.44

        .FlangeLength = 4#
        .BendAngle = 90#

        .Tolerance = 0.0001
        .ExpectedFlangeCount = 1

    End With

End Sub

' ==========================================
' VALIDATE INPUT PARAMETERS
' ==========================================

Public Function ValidateEngineeringParameters() As Boolean

    ValidateEngineeringParameters = False

    With SMParams

        If .BaseLength <= 0 Then Exit Function
        If .BaseWidth <= 0 Then Exit Function

        If .thickness <= 0 Then Exit Function

        If .FlangeLength <= 0 Then Exit Function

        If .KFactor <= 0 Then Exit Function
        If .KFactor > 0.5 Then Exit Function

        If .BendAngle <= 0 Then Exit Function
        If .BendAngle >= 180 Then Exit Function

        If .Tolerance <= 0 Then Exit Function

        If .ExpectedFlangeCount < 1 Then Exit Function

        If .insideRadius <= 0 Then Exit Function
        If .FlangeLength <= .insideRadius + .thickness _
            Then Exit Function

        If Abs(.OutsideRadius - _
            (.insideRadius + .thickness)) > _
            .Tolerance Then Exit Function

    End With

    ValidateEngineeringParameters = True

End Function

' ==========================================
' UNIT CONVERSION
' ==========================================

Public Function InchToMeter( _
    ByVal value As Double) As Double

    InchToMeter = value * SM_INCH

End Function

Public Function MeterToInch( _
    ByVal value As Double) As Double

    MeterToInch = value / SM_INCH

End Function

Public Function DegreeToRadian( _
    ByVal value As Double) As Double

    DegreeToRadian = value * SM_PI / 180#

End Function

' ==========================================
' PARAMETER REPORT
' ==========================================

Public Sub PrintEngineeringParameters()

    Debug.Print "================================"
    Debug.Print "ENGINEERING PARAMETERS V1.0"
    Debug.Print "================================"

    With SMParams

        Debug.Print "Base length: " & .BaseLength & " in"
        Debug.Print "Base width: " & .BaseWidth & " in"

        Debug.Print "Thickness: " & .thickness & " in"

        Debug.Print "Inside radius: " & .insideRadius & " in"
        Debug.Print "Outside radius: " & .OutsideRadius & " in"

        Debug.Print "K-Factor: " & .KFactor

        Debug.Print "Flange length: " & .FlangeLength & " in"
        Debug.Print "Bend angle: " & .BendAngle & " deg"

        Debug.Print "Tolerance: " & .Tolerance & " in"

        Debug.Print "Expected flanges: " & _
            .ExpectedFlangeCount

    End With

    Debug.Print "================================"

End Sub

' ==========================================
' STANDALONE TEST
' ==========================================

Public Sub TEST_025A()

    LoadDefaultSheetMetalParameters

    PrintEngineeringParameters

    If ValidateEngineeringParameters() Then

        Debug.Print "PARAMETER VALIDATION: PASS"

        MsgBox "TEST 025A - PASS"

    Else

        Debug.Print "PARAMETER VALIDATION: FAIL"

        MsgBox "TEST 025A - FAIL"

    End If

End Sub


