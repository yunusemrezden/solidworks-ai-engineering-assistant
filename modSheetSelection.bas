Attribute VB_Name = "modSheetSelection"

Option Explicit

Public Type SheetSelectionResult
    Found As Boolean
    sheetName As String
    SheetIndex As Long
    WidthIn As Double
    HeightIn As Double
    ScaleFactor As Double
    usableW As Double
    usableH As Double
    requiredW As Double
    requiredH As Double
End Type

Public Function CalculateDynamicSheet( _
    ByVal swModel As Object, _
    ByRef result As SheetSelectionResult) As Boolean

    Dim swBody As Object
    Dim bodies As Variant
    Dim bounds As Variant

    Dim minX As Double, maxX As Double
    Dim minY As Double, maxY As Double
    Dim minZ As Double, maxZ As Double

    Dim X As Double, Y As Double, Z As Double

    Dim sheetNames As Variant
    Dim sheetWidths As Variant
    Dim sheetHeights As Variant
    Dim scales As Variant

    Dim usableW As Double
    Dim usableH As Double
    Dim requiredW As Double
    Dim requiredH As Double

    Dim isoSize As Double
    Dim s As Double

    Dim i As Long, j As Long, k As Long

    result.Found = False

    If swModel Is Nothing Then
        Err.Raise 5, , "Open a part first."
    End If

    If swModel.GetType <> 1 Then
        Err.Raise 5, , "Part document required."
    End If

    bodies = swModel.GetBodies2(0, False)

    If IsEmpty(bodies) Then
        Err.Raise 5, , "No solid bodies found."
    End If

    minX = 1E+30
    minY = 1E+30
    minZ = 1E+30

    maxX = -1E+30
    maxY = -1E+30
    maxZ = -1E+30

    For k = LBound(bodies) To UBound(bodies)

        Set swBody = bodies(k)
        bounds = swBody.GetBodyBox

        If bounds(0) < minX Then minX = bounds(0)
        If bounds(1) < minY Then minY = bounds(1)
        If bounds(2) < minZ Then minZ = bounds(2)

        If bounds(3) > maxX Then maxX = bounds(3)
        If bounds(4) > maxY Then maxY = bounds(4)
        If bounds(5) > maxZ Then maxZ = bounds(5)

    Next k

    ' API meters to production inches

    X = (maxX - minX) / 0.0254
    Y = (maxY - minY) / 0.0254
    Z = (maxZ - minZ) / 0.0254

    sheetNames = Array("ANSI A", "ANSI B", _
                       "ANSI C", "ANSI D", "ANSI E")

    sheetWidths = Array(11#, 17#, 22#, 34#, 44#)

    sheetHeights = Array(8.5, 11#, 17#, 22#, 34#)

    scales = Array(1#, 0.5, 0.25, _
                   0.2, 0.1, 0.05)

    isoSize = Sqr(X * X + Y * Y + Z * Z)

    For j = LBound(scales) To UBound(scales)

        s = scales(j)

        For i = LBound(sheetNames) To UBound(sheetNames)

            usableW = sheetWidths(i) - 1#
            usableH = sheetHeights(i) - 2.75

            requiredW = _
                (X + MaxValue(Z, isoSize)) * s + 2#

            requiredH = _
                (Y + MaxValue(Z, isoSize)) * s + 1.5

            If requiredW <= usableW And _
               requiredH <= usableH Then

                With result

                    .Found = True
                    .sheetName = sheetNames(i)
                    .SheetIndex = i
                    .WidthIn = sheetWidths(i)
                    .HeightIn = sheetHeights(i)
                    .ScaleFactor = s
                    .usableW = usableW
                    .usableH = usableH
                    .requiredW = requiredW
                    .requiredH = requiredH

                End With

                CalculateDynamicSheet = True

                Exit Function

            End If

        Next i

    Next j

End Function

Public Sub SelectDynamicSheet()

    Dim swApp As Object
    Dim swModel As Object
    Dim result As SheetSelectionResult
    Dim report As String

    On Error GoTo Failed

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If Not CalculateDynamicSheet(swModel, result) Then

        MsgBox "No suitable sheet and scale found."
        Exit Sub

    End If

    report = "DYNAMIC SHEET SELECTION V2" & vbCrLf
    report = report & vbCrLf

    report = report & "Model: " & _
        swModel.GetTitle & vbCrLf

    report = report & "Selected sheet: " & _
        result.sheetName & vbCrLf

    report = report & "Selected scale: 1:" & _
        Format(1# / result.ScaleFactor, "0.##") & vbCrLf

    report = report & vbCrLf

    report = report & "Usable width: " & _
        Format(result.usableW, "0.000") & " in" & vbCrLf

    report = report & "Usable height: " & _
        Format(result.usableH, "0.000") & " in" & vbCrLf

    report = report & "Required width: " & _
        Format(result.requiredW, "0.000") & " in" & vbCrLf

    report = report & "Required height: " & _
        Format(result.requiredH, "0.000") & " in" & vbCrLf

    report = report & vbCrLf & _
        "FIT ANALYSIS: PASSED"

    MsgBox report

    Exit Sub

Failed:

    MsgBox "SHEET SELECTION ERROR" & vbCrLf & _
        Err.Number & ": " & Err.Description

End Sub

Private Function MaxValue( _
    ByVal a As Double, _
    ByVal b As Double) As Double

    If a > b Then
        MaxValue = a
    Else
        MaxValue = b
    End If

End Function


