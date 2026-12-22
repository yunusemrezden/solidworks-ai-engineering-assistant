Attribute VB_Name = "modHorizontalOrdinate"

Option Explicit

Public Sub HorizontalOrdinate()

    Dim swApp As Object
    Dim swModel As Object
    Dim swView As Object
    Dim swComp As Object
    Dim swEdge As Object
    Dim swCurve As Object
    Dim swVertex As Object

    Dim originVertex As Object
    Dim endVertex As Object
    Dim leftHole As Object
    Dim rightHole As Object

    Dim comps As Variant
    Dim edges As Variant
    Dim p As Variant
    Dim c As Variant
    Dim bounds As Variant

    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim result As Long

    Dim minScore As Double
    Dim maxScore As Double
    Dim score As Double
    Dim leftX As Double
    Dim rightX As Double

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then Exit Sub
    If swModel.GetType <> 3 Then Exit Sub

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

    minScore = 1E+30
    maxScore = -1E+30
    leftX = 1E+30
    rightX = -1E+30

    comps = swView.GetVisibleComponents

    If Not IsArray(comps) Then Exit Sub

    For i = LBound(comps) To UBound(comps)

        Set swComp = comps(i)
        edges = swView.GetVisibleEntities2(swComp, 1)

        If IsArray(edges) Then

            For j = LBound(edges) To UBound(edges)

                Set swEdge = edges(j)
                Set swCurve = swEdge.GetCurve

                If swCurve.IsLine Then

                    For k = 0 To 1

                        If k = 0 Then
                            Set swVertex = swEdge.GetStartVertex
                        Else
                            Set swVertex = swEdge.GetEndVertex
                        End If

                        If Not swVertex Is Nothing Then

                            p = swVertex.GetPoint

                            ' Find bottom-left corner
                            score = p(0) + p(1)

                            If score < minScore Then
                                minScore = score
                                Set originVertex = swVertex
                            End If

                            ' Find bottom-right corner
                            score = p(0) - p(1)

                            If score > maxScore Then
                                maxScore = score
                                Set endVertex = swVertex
                            End If

                        End If

                    Next k

                ElseIf swCurve.IsCircle Then

                    c = swCurve.CircleParams

                    ' Use lower row of holes
                    If c(1) < 0 Then

                        If c(0) < leftX Then
                            leftX = c(0)
                            Set leftHole = swEdge
                        End If

                        If c(0) > rightX Then
                            rightX = c(0)
                            Set rightHole = swEdge
                        End If

                    End If

                End If

            Next j

        End If

    Next i

    If originVertex Is Nothing Then GoTo Failed
    If endVertex Is Nothing Then GoTo Failed
    If leftHole Is Nothing Then GoTo Failed
    If rightHole Is Nothing Then GoTo Failed

    If leftHole Is rightHole Then GoTo Failed

    bounds = swView.GetOutline

    swModel.ActivateView swView.Name
    swModel.ClearSelection2 True

    ' Select ordinate origin first
    If Not swView.SelectEntity( _
        originVertex, False) Then GoTo Failed

    ' Select hole centers and end vertex
    If Not swView.SelectEntity( _
        leftHole, True) Then GoTo Failed

    If Not swView.SelectEntity( _
        rightHole, True) Then GoTo Failed

    If Not swView.SelectEntity( _
        endVertex, True) Then GoTo Failed

    ' 3 = Horizontal ordinate dimension
    result = swModel.Extension.AddOrdinateDimension( _
        3, _
        (bounds(0) + bounds(2)) / 2, _
        bounds(1) - 0.015, _
        0)

    swModel.ClearSelection2 True
    swModel.SetPickMode
    swModel.ForceRebuild3 False
    swModel.GraphicsRedraw2

    MsgBox "ORDINATE TEST 006-A" & vbCrLf & _
        "API result: " & result & vbCrLf & _
        "Expected success code: 0"

    Exit Sub

Failed:

    swModel.ClearSelection2 True
    MsgBox "Geometry or selection failed."

End Sub


