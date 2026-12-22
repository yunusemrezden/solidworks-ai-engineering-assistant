Attribute VB_Name = "modExportDXF"

Option Explicit

Public Sub ExportDrawingDXF()

    Dim swApp As Object
    Dim swModel As Object
    Dim swExt As Object

    Dim drawingPath As String
    Dim dxfPath As String

    Dim errors As Long
    Dim warnings As Long
    Dim result As Boolean

    On Error GoTo Failed

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    ' Validate active document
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

    ' Generate portable output path
    dxfPath = Left$(drawingPath, _
        InStrRev(drawingPath, ".") - 1) _
        & "_DRAWING.dxf"

    ' Prevent accidental overwrite
    If Dir$(dxfPath) <> "" Then

        If MsgBox("DXF already exists." & vbCrLf & _
            "Overwrite existing file?", _
            vbYesNo + vbQuestion) <> vbYes Then

            Exit Sub

        End If

    End If

    Set swExt = swModel.Extension

    swModel.ForceRebuild3 False
    swModel.ClearSelection2 True

    ' Export using native SolidWorks API
    result = swExt.SaveAs( _
        dxfPath, _
        0, _
        1, _
        Nothing, _
        errors, _
        warnings)

    ' Validate export result
    If result And errors = 0 Then

        If Dir$(dxfPath) <> "" Then

            If FileLen(dxfPath) > 0 Then

                MsgBox "DRAWING DXF EXPORT - SUCCESS" _
                    & vbCrLf & "File: " & dxfPath _
                    & vbCrLf & "Errors: " & errors _
                    & vbCrLf & "Warnings: " & warnings _
                    & vbCrLf & "Size: " _
                    & FileLen(dxfPath) & " bytes"

            Else

                MsgBox "Exported DXF is empty."

            End If

        Else

            MsgBox "Export file not found."

        End If

    Else

        MsgBox "DXF EXPORT FAILED" _
            & vbCrLf & "Errors: " & errors _
            & vbCrLf & "Warnings: " & warnings

    End If

    Exit Sub

Failed:

    MsgBox "DXF EXPORT ERROR" _
        & vbCrLf & Err.Number _
        & ": " & Err.Description

End Sub


