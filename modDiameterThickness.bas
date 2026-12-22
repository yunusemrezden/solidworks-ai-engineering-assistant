Attribute VB_Name = "modDiameterThickness"

Option Explicit

Public Sub DiameterThickness()

    Dim swApp As Object
    Dim swModel As Object
    Dim swView As Object
    Dim swComp As Object
    Dim swEdge As Object
    Dim swCurve As Object
    Dim swDim As Object

    Dim swStart As Object
    Dim swEnd As Object
    Dim thicknessEdge As Object

    Dim comps As Variant
    Dim edges As Variant
    Dim bounds As Variant
    Dim p1 As Variant
    Dim p2 As Variant

    Dim i As Long
    Dim j As Long

    Dim diameterDone As Boolean
    Dim thicknessDone As Boolean

    Dim edgeLength As Double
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

        comps = swView.GetVisibleComponents
        bounds = swView.GetOutline

        ' FRONT VIEW - DIAMETER
        If swView.Name = "Drawing View1" Then

            If IsArray(comps) Then

                For i = LBound(comps) To UBound(comps)

                    Set swComp = comps(i)

                    edges = swView.GetVisibleEntities2( _
                        swComp, 1)

                    If IsArray(edges) Then

                        For j = LBound(edges) To UBound(edges)

                            Set swEdge = edges(j)
                            Set swCurve = swEdge.GetCurve

                            If swCurve.IsCircle Then

                                swModel.ActivateView swView.Name
                                swModel.ClearSelection2 True

                                If swView.SelectEntity( _
                                    swEdge, False) Then

                                    Set swDim = _
                                        swModel.AddDiameterDimension2( _
                                        bounds(2) + 0.012, _
                                        bounds(3) + 0.02, 0)

                                    If Not swDim Is Nothing Then
                                        diameterDone = True
                                        Exit For
                                    End If

                                End If

                            End If

                        Next j

                    End If

                    If diameterDone Then Exit For

                Next i

            End If

        End If

        ' TOP VIEW - THICKNESS
        If swView.Name = "Drawing View2" Then

            minLength = 1E+30

            If IsArray(comps) Then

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

                                If edgeLength < minLength Then

                                    minLength = edgeLength
                                    Set thicknessEdge = swEdge

                                End If

                            End If

                        Next j

                    End If

                Next i

            End If

            If Not thicknessEdge Is Nothing Then

                swModel.ActivateView swView.Name
                swModel.ClearSelection2 True

                If swView.SelectEntity( _
                    thicknessEdge, False) Then

                    Set swDim = swModel.AddVerticalDimension2( _
                        bounds(2) + 0.012, _
                        (bounds(1) + bounds(3)) / 2, 0)

                    If Not swDim Is Nothing Then
                        thicknessDone = True
                    End If

                End If

            End If

        End If

        Set swView = swView.GetNextView

    Loop

    swModel.ClearSelection2 True
    swModel.ForceRebuild3 False

    MsgBox "DIMENSION TEST 005-C" & vbCrLf & _
        "Diameter created: " & diameterDone & vbCrLf & _
        "Thickness created: " & thicknessDone

End Sub


