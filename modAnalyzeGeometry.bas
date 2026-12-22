Attribute VB_Name = "modAnalyzeGeometry"

Option Explicit

Public Sub AnalyzeGeometry()

    Dim swApp As Object
    Dim swModel As Object
    Dim swView As Object
    Dim swComp As Object
    Dim swEdge As Object
    Dim swCurve As Object

    Dim comps As Variant
    Dim edges As Variant

    Dim i As Long
    Dim j As Long

    Dim lineCount As Long
    Dim circleCount As Long
    Dim otherCount As Long

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then Exit Sub

    If swModel.GetType <> 3 Then
        MsgBox "Open a drawing first."
        Exit Sub
    End If

    ' Set document units to IPS
    swModel.Extension.SetUserPreferenceInteger _
        swUnitSystem, 0, swUnitSystem_IPS

    Set swView = swModel.GetFirstView
    Set swView = swView.GetNextView

    Do While Not swView Is Nothing

        If swView.Name = "Drawing View1" Then
            Exit Do
        End If

        Set swView = swView.GetNextView

    Loop

    If swView Is Nothing Then
        MsgBox "Front view not found."
        Exit Sub
    End If

    comps = swView.GetVisibleComponents

    If IsEmpty(comps) Then
        MsgBox "No visible components."
        Exit Sub
    End If

    For i = LBound(comps) To UBound(comps)

        Set swComp = comps(i)

        edges = swView.GetVisibleEntities2( _
            swComp, 1)

        If IsArray(edges) Then

            For j = LBound(edges) To UBound(edges)

                Set swEdge = edges(j)
                Set swCurve = swEdge.GetCurve

                If Not swCurve Is Nothing Then

                    If swCurve.IsLine Then
                        lineCount = lineCount + 1

                    ElseIf swCurve.IsCircle Then
                        circleCount = circleCount + 1

                    Else
                        otherCount = otherCount + 1

                    End If

                End If

            Next j

        End If

    Next i

    swModel.ForceRebuild3 False

    MsgBox "GEOMETRY ANALYSIS" & vbCrLf & _
        "Unit system: IPS" & vbCrLf & _
        "Linear edges: " & lineCount & vbCrLf & _
        "Circular edges: " & circleCount & vbCrLf & _
        "Other edges: " & otherCount

End Sub


