Attribute VB_Name = "modInspectLayout"

Option Explicit

Public Sub InspectLayout()

    Dim swApp As Object
    Dim swDrawing As Object
    Dim swSheet As Object
    Dim swView As Object

    Dim w As Double
    Dim h As Double

    Dim pos As Variant
    Dim bounds As Variant
    Dim report As String

    Set swApp = Application.SldWorks
    Set swDrawing = swApp.ActiveDoc

    If swDrawing Is Nothing Then Exit Sub

    If swDrawing.GetType <> 3 Then
        MsgBox "Open a drawing first."
        Exit Sub
    End If

    Set swSheet = swDrawing.GetCurrentSheet

    swSheet.GetSize w, h

    report = "DRAWING DIAGNOSTICS" & vbCrLf
    report = report & "Sheet width: " & w * 1000 & " mm" & vbCrLf
    report = report & "Sheet height: " & h * 1000 & " mm" & vbCrLf

    Set swView = swDrawing.GetFirstView
    Set swView = swView.GetNextView

    Do While Not swView Is Nothing

        pos = swView.position
        bounds = swView.GetOutline

        report = report & vbCrLf
        report = report & "View: " & swView.Name & vbCrLf
        report = report & "Orientation: " & swView.GetOrientationName & vbCrLf
        report = report & "Scale: " & swView.ScaleDecimal & vbCrLf

        report = report & "X: " & Round(pos(0) * 1000, 2) & " mm" & vbCrLf
        report = report & "Y: " & Round(pos(1) * 1000, 2) & " mm" & vbCrLf

        report = report & "Width: " & Round((bounds(2) - bounds(0)) * 1000, 2) & " mm" & vbCrLf

        report = report & "Height: " & Round((bounds(3) - bounds(1)) * 1000, 2) & " mm" & vbCrLf

        Set swView = swView.GetNextView

    Loop

    Debug.Print report
    MsgBox report

End Sub

