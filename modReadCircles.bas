Attribute VB_Name = "modReadCircles"

Option Explicit

Public Sub ReadCircles()

    Dim swApp As Object
    Dim swModel As Object
    Dim swView As Object
    Dim swComp As Object
    Dim swEdge As Object
    Dim swCurve As Object

    Dim comps As Variant
    Dim edges As Variant
    Dim circleData As Variant

    Dim i As Long
    Dim j As Long
    Dim holeCount As Long

    Dim report As String

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then Exit Sub

    If swModel.GetType <> 3 Then
        MsgBox "Open a drawing first."
        Exit Sub
    End If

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

    If Not IsArray(comps) Then Exit Sub

    report = "CIRCULAR GEOMETRY ANALYSIS" & vbCrLf

    For i = LBound(comps) To UBound(comps)

        Set swComp = comps(i)

        edges = swView.GetVisibleEntities2( _
            swComp, 1)

        If IsArray(edges) Then

            For j = LBound(edges) To UBound(edges)

                Set swEdge = edges(j)
                Set swCurve = swEdge.GetCurve

                If Not swCurve Is Nothing Then

                    If swCurve.IsCircle Then

                        circleData = swCurve.CircleParams

                        If IsArray(circleData) Then

                            holeCount = holeCount + 1

                            report = report & vbCrLf
                            report = report & "Circle " & _
                                holeCount & vbCrLf

                            report = report & "X: " & _
                                Format(circleData(0) / _
                                0.0254, "0.000") & vbCrLf

                            report = report & "Y: " & _
                                Format(circleData(1) / _
                                0.0254, "0.000") & vbCrLf

                            report = report & "Z: " & _
                                Format(circleData(2) / _
                                0.0254, "0.000") & vbCrLf

                            report = report & "Diameter: " & _
                                Format(2 * circleData(6) / _
                                0.0254, "0.000") & vbCrLf

                        End If

                    End If

                End If

            Next j

        End If

    Next i

    report = report & vbCrLf & _
        "Total circles: " & holeCount

    Debug.Print report
    MsgBox report

End Sub


