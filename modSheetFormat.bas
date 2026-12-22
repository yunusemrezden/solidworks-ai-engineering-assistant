Attribute VB_Name = "modSheetFormat"

Option Explicit

Public Sub ApplyNativeSheetFormat()

    Dim swApp As Object
    Dim swModel As Object
    Dim swSheet As Object

    Dim formatPath As String
    Dim reloadResult As Long
    Dim sheetWidth As Double
    Dim sheetHeight As Double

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

    ' Validate ANSI A landscape sheet
    If Abs(sheetWidth - 0.2794) > 0.0001 Or _
       Abs(sheetHeight - 0.2159) > 0.0001 Then

        MsgBox "ANSI A landscape sheet required."
        Exit Sub

    End If

    ' Read existing native sheet format
    formatPath = swSheet.GetTemplateName

    If LCase$(Mid$(formatPath, _
        InStrRev(formatPath, "\") + 1)) _
        <> "a - landscape.slddrt" Then

        formatPath = ""

    End If

    ' Request path if format is unavailable
    If Len(formatPath) > 0 Then
        If Dir$(formatPath) = "" Then
            formatPath = ""
        End If
    End If

    If formatPath = "" Then

        formatPath = InputBox( _
            "Enter the full path to:" & vbCrLf & _
            "a - landscape.slddrt", _
            "Native Sheet Format")

    End If

    If formatPath = "" Then Exit Sub

    If Dir$(formatPath) = "" Then
        MsgBox "Sheet format file not found."
        Exit Sub
    End If

    If LCase$(Mid$(formatPath, _
        InStrRev(formatPath, "\") + 1)) _
        <> "a - landscape.slddrt" Then

        MsgBox "Select the ANSI A landscape format."
        Exit Sub

    End If

    ' Apply native sheet format
    swSheet.SetTemplateName formatPath

    reloadResult = swSheet.ReloadTemplate(True)

    swModel.ForceRebuild3 False
    swModel.GraphicsRedraw2
    swModel.ViewZoomtofit2

    MsgBox "SHEET FORMAT DIAGNOSTICS" & vbCrLf & _
        "Format: " & swSheet.GetTemplateName & vbCrLf & _
        "Reload result: " & reloadResult & vbCrLf & _
        "Width: " & Round(sheetWidth / 0.0254, 3) & _
        " in" & vbCrLf & _
        "Height: " & Round(sheetHeight / 0.0254, 3) & _
        " in"

    Exit Sub

Failed:

    MsgBox "SHEET FORMAT ERROR" & vbCrLf & _
        Err.Number & ": " & Err.Description

End Sub


