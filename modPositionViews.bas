Attribute VB_Name = "modPositionViews"

Option Explicit

Public Sub PositionViews()

    Dim swApp As Object
    Dim swDrawing As Object
    Dim swView As Object
    Dim coords(1) As Double
    Dim actual As Variant
    Dim report As String

    Set swApp = Application.SldWorks
    Set swDrawing = swApp.ActiveDoc

    If swDrawing Is Nothing Then Exit Sub

    If swDrawing.GetType <> 3 Then
        MsgBox "Open a drawing first."
        Exit Sub
    End If

    swDrawing.ClearSelection2 True

    Set swView = swDrawing.GetFirstView
    Set swView = swView.GetNextView

    Do While Not swView Is Nothing

        Select Case swView.Name

            Case "Drawing View1"
                coords(0) = 0.08
                coords(1) = 0.075

            Case "Drawing View2"
                coords(0) = 0.08
                coords(1) = 0.16

            Case "Drawing View3"
                coords(0) = 0.205
                coords(1) = 0.075

            Case "Drawing View4"
                coords(0) = 0.205
                coords(1) = 0.155

            Case Else
                actual = swView.position
                coords(0) = actual(0)
                coords(1) = actual(1)

        End Select

        swView.position = coords

        Set swView = swView.GetNextView

    Loop

    swDrawing.ForceRebuild3 False
    swDrawing.ViewZoomtofit2

    ' Verify actual positions
    Set swView = swDrawing.GetFirstView
    Set swView = swView.GetNextView

    report = "LAYOUT VERIFICATION" & vbCrLf

    Do While Not swView Is Nothing

        actual = swView.position

        report = report & vbCrLf & swView.Name
        report = report & vbCrLf & _
            "X: " & Round(actual(0) * 1000, 2)
        report = report & vbCrLf & _
            "Y: " & Round(actual(1) * 1000, 2)
        report = report & vbCrLf

        Set swView = swView.GetNextView

    Loop

    MsgBox report

End Sub


