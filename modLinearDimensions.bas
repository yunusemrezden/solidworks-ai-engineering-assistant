Attribute VB_Name = "modLinearDimensions"

Option Explicit

Public Sub LinearDimensions()

    Dim swApp As Object
    Dim swModel As Object
    Dim swView As Object
    Dim swComp As Object
    Dim swEdge As Object
    Dim swCurve As Object
    Dim swStart As Object
    Dim swEnd As Object

    Dim longEdge As Object
    Dim shortEdge As Object
    Dim swDim As Object

    Dim comps As Variant
    Dim edges As Variant
    Dim p1 As Variant
    Dim p2 As Variant
    Dim bounds As Variant

    Dim i As Long
    Dim j As Long
    Dim count As Long

    Dim edgeLength As Double
    Dim maxLength As Double
    Dim minLength As Double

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

    maxLength = 0
    minLength = 1E+30

    comps = swView.GetVisibleComponents

    If Not IsArray(comps) Then Exit Sub

    For i = LBound(comps) To UBound(comps)

        Set swComp = comps(i)

        edges = swView.GetVisibleEntities2( _
            swComp, 1)

        If IsArray(edges) Then

            For j = LBound(edges) To UBound(edges)

                Set swEdge = edges(j)
                Set swCurve = swEdge.GetCurve

                If swCurve.IsLine Then

                    Set swStart = swEdge.GetStartVertex
                    Set swEnd = swEdge.GetEndVertex

                    p1 = swStart.GetPoint
                    p2 = swEnd.GetPoint

                    edgeLength = Sqr( _
                        (p2(0) - p1(0)) ^ 2 + _
                        (p2(1) - p1(1)) ^ 2 + _
                        (p2(2) - p1(2)) ^ 2)

                    If edgeLength > maxLength Then

                        maxLength = edgeLength
                        Set longEdge = swEdge

                    End If

                    If edgeLength < minLength Then

                        minLength = edgeLength
                        Set shortEdge = swEdge

                    End If

                End If

            Next j

        End If

    Next i

    If longEdge Is Nothing Then
        MsgBox "Long edge not found."
        Exit Sub
    End If

    If shortEdge Is Nothing Then
        MsgBox "Short edge not found."
        Exit Sub
    End If

    bounds = swView.GetOutline

    swModel.ActivateView swView.Name
    swModel.ClearSelection2 True

    ' Add horizontal dimension
    If swView.SelectEntity(longEdge, False) Then

        Set swDim = swModel.AddHorizontalDimension2( _
            (bounds(0) + bounds(2)) / 2, _
            bounds(3) + 0.012, 0)

        If Not swDim Is Nothing Then
            count = count + 1
        End If

    End If

    swModel.ClearSelection2 True

    ' Add vertical dimension
    If swView.SelectEntity(shortEdge, False) Then

        Set swDim = swModel.AddVerticalDimension2( _
            bounds(0) - 0.012, _
            (bounds(1) + bounds(3)) / 2, 0)

        If Not swDim Is Nothing Then
            count = count + 1
        End If

    End If

    swModel.ClearSelection2 True
    swModel.ForceRebuild3 False

    MsgBox "DIMENSION ANALYSIS" & vbCrLf & _
        "Longest edge: " & _
        Format(maxLength / 0.0254, "0.000") & _
        " in" & vbCrLf & _
        "Shortest edge: " & _
        Format(minLength / 0.0254, "0.000") & _
        " in" & vbCrLf & _
        "Dimensions created: " & count & "/2"

End Sub


