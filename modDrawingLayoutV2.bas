Attribute VB_Name = "modDrawingLayoutV2"

Option Explicit

Public Sub ApplyDrawingLayoutV2()

    Dim swApp As Object
    Dim swModel As Object
    Dim swSheet As Object
    Dim swView As Object

    Dim views(1 To 4) As Object

    Dim sheetWidth As Double
    Dim sheetHeight As Double

    Dim i As Long
    Dim viewCount As Long
    Dim report As String
    Dim pos As Variant

    On Error GoTo Failed

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "No active document."
        Exit Sub
    End If

    If swModel.GetType <> 3 Then
        MsgBox "Open a drawing first."
        Exit Sub
    End If

    Set swSheet = swModel.GetCurrentSheet

    swSheet.GetSize sheetWidth, sheetHeight

    ' Validate ANSI A landscape
    If Abs(sheetWidth - 0.2794) > 0.0001 Or _
       Abs(sheetHeight - 0.2159) > 0.0001 Then

        MsgBox "ANSI A landscape required."
        Exit Sub

    End If

    ' Collect drawing views
    Set swView = swModel.GetFirstView
    Set swView = swView.GetNextView

    Do While Not swView Is Nothing

        viewCount = viewCount + 1

        If viewCount > 4 Then
            MsgBox "Expected exactly four views."
            Exit Sub
        End If

        Set views(viewCount) = swView

        Set swView = swView.GetNextView

    Loop

    If viewCount <> 4 Then
        MsgBox "Expected exactly four views."
        Exit Sub
    End If

    ' Validate known test view sequence
    If views(1).GetOrientationName <> "*Front" Or _
       views(4).GetOrientationName <> "*Isometric" Then

        MsgBox "Unexpected view sequence."
        Exit Sub

    End If

    ' Apply sheet scale 1:4
    swSheet.SetScale 1, 4, True, True

    For i = 1 To 4
        views(i).UseSheetScale = 1
    Next i

    swModel.ForceRebuild3 False

    ' Coordinates are in meters
    ' Front view
    SetViewPosition views(1), 0.095, 0.105

    ' Top view
    SetViewPosition views(2), 0.095, 0.175

    ' Right view
    SetViewPosition views(3), 0.21, 0.105

    ' Isometric view
    SetViewPosition views(4), 0.21, 0.175

    swModel.ClearSelection2 True
    swModel.ForceRebuild3 False
    swModel.GraphicsRedraw2
    swModel.ViewZoomtofit2

    report = "DRAWING LAYOUT V2" & vbCrLf
    report = report & "Target scale: 1:4" & vbCrLf
    report = report & "Views processed: 4" & vbCrLf

    For i = 1 To 4

        pos = views(i).position

        report = report & vbCrLf & _
            views(i).Name & _
            " | Scale: " & views(i).ScaleDecimal & _
            vbCrLf & _
            "X: " & Round(pos(0) * 1000, 2) & _
            " mm" & _
            " | Y: " & Round(pos(1) * 1000, 2) & _
            " mm" & vbCrLf

    Next i

    MsgBox report

    Exit Sub

Failed:

    MsgBox "LAYOUT V2 ERROR" & vbCrLf & _
        Err.Number & ": " & Err.Description

End Sub


Private Sub SetViewPosition( _
    ByVal swView As Object, _
    ByVal X As Double, _
    ByVal Y As Double)

    Dim coords(0 To 1) As Double
    Dim vPosition As Variant

    coords(0) = X
    coords(1) = Y

    vPosition = coords

    swView.position = vPosition

End Sub


