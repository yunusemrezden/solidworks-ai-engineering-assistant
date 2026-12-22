Attribute VB_Name = "modModelAnalysis"

Option Explicit

Public Sub AnalyzeModelBoundingBox()

    Dim swApp As Object
    Dim swModel As Object
    Dim swBody As Object

    Dim bodies As Variant
    Dim bounds As Variant

    Dim minX As Double
    Dim minY As Double
    Dim minZ As Double

    Dim maxX As Double
    Dim maxY As Double
    Dim maxZ As Double

    Dim sizeX As Double
    Dim sizeY As Double
    Dim sizeZ As Double

    Dim i As Long
    Dim report As String

    On Error GoTo Failed

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "Open a part first."
        Exit Sub
    End If

    If swModel.GetType <> 1 Then
        MsgBox "Active document must be a part."
        Exit Sub
    End If

    bodies = swModel.GetBodies2(0, False)

    If IsEmpty(bodies) Then
        MsgBox "No solid bodies found."
        Exit Sub
    End If

    minX = 1E+30
    minY = 1E+30
    minZ = 1E+30

    maxX = -1E+30
    maxY = -1E+30
    maxZ = -1E+30

    For i = LBound(bodies) To UBound(bodies)

        Set swBody = bodies(i)

        bounds = swBody.GetBodyBox

        If bounds(0) < minX Then minX = bounds(0)
        If bounds(1) < minY Then minY = bounds(1)
        If bounds(2) < minZ Then minZ = bounds(2)

        If bounds(3) > maxX Then maxX = bounds(3)
        If bounds(4) > maxY Then maxY = bounds(4)
        If bounds(5) > maxZ Then maxZ = bounds(5)

    Next i

    sizeX = maxX - minX
    sizeY = maxY - minY
    sizeZ = maxZ - minZ

    report = "MODEL BOUNDING BOX ANALYSIS" & vbCrLf
    report = report & vbCrLf

    report = report & "Model: " & _
        swModel.GetTitle & vbCrLf

    report = report & "Solid bodies: " & _
        UBound(bodies) - LBound(bodies) + 1 & vbCrLf

    report = report & vbCrLf & "INCH:" & vbCrLf

    report = report & "X: " & _
        Format(sizeX / 0.0254, "0.000") & vbCrLf

    report = report & "Y: " & _
        Format(sizeY / 0.0254, "0.000") & vbCrLf

    report = report & "Z: " & _
        Format(sizeZ / 0.0254, "0.000") & vbCrLf

    report = report & vbCrLf & "MILLIMETER:" & vbCrLf

    report = report & "X: " & _
        Format(sizeX * 1000, "0.000") & vbCrLf

    report = report & "Y: " & _
        Format(sizeY * 1000, "0.000") & vbCrLf

    report = report & "Z: " & _
        Format(sizeZ * 1000, "0.000")

    MsgBox report

    Exit Sub

Failed:

    MsgBox "MODEL ANALYSIS ERROR" & vbCrLf & _
        Err.Number & ": " & Err.Description

End Sub


