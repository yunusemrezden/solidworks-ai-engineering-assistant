Attribute VB_Name = "modExportPDF"

Option Explicit

Public Sub ExportPDF()

    Dim swApp As Object
    Dim swModel As Object
    Dim swExt As Object

    Dim drawingPath As String
    Dim pdfPath As String

    Dim errors As Long
    Dim warnings As Long
    Dim result As Boolean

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

    drawingPath = swModel.GetPathName

    If drawingPath = "" Then
        MsgBox "Save the drawing first."
        Exit Sub
    End If

    pdfPath = Left$(drawingPath, _
        InStrRev(drawingPath, ".") - 1) & ".pdf"

    ' Prevent accidental overwrite
    If Dir$(pdfPath) <> "" Then

        If MsgBox("PDF already exists." & vbCrLf & _
            "Overwrite existing file?", _
            vbYesNo + vbQuestion) <> vbYes Then

            Exit Sub

        End If

    End If

    Set swExt = swModel.Extension

    swModel.ForceRebuild3 False
    swModel.ClearSelection2 True

    result = swExt.SaveAs( _
        pdfPath, _
        0, _
        1, _
        Nothing, _
        errors, _
        warnings)

    If result And errors = 0 Then

        If Dir$(pdfPath) <> "" Then

            MsgBox "PDF EXPORT - SUCCESS" & vbCrLf & _
                "File: " & pdfPath & vbCrLf & _
                "Errors: " & errors & vbCrLf & _
                "Warnings: " & warnings

        Else

            MsgBox "Export file not found."

        End If

    Else

        MsgBox "PDF EXPORT FAILED" & vbCrLf & _
            "Errors: " & errors & vbCrLf & _
            "Warnings: " & warnings

    End If

    Exit Sub

Failed:

    MsgBox "PDF EXPORT ERROR" & vbCrLf & _
        Err.Number & ": " & Err.Description

End Sub


