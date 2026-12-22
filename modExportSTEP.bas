Attribute VB_Name = "modExportSTEP"

Option Explicit

Public Sub ExportSTEP()

    Dim swApp As Object
    Dim swModel As Object
    Dim swExt As Object

    Dim modelPath As String
    Dim stepPath As String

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

    If swModel.GetType <> 1 And _
       swModel.GetType <> 2 Then

        MsgBox "Open a part or assembly."
        Exit Sub

    End If

    modelPath = swModel.GetPathName

    If modelPath = "" Then
        MsgBox "Save the model first."
        Exit Sub
    End If

    stepPath = Left$(modelPath, _
        InStrRev(modelPath, ".") - 1) & ".step"

    If Dir$(stepPath) <> "" Then
        MsgBox "STEP file already exists." & vbCrLf & _
               "Rename or remove it before exporting."
        Exit Sub
    End If

    Set swExt = swModel.Extension

    swModel.ForceRebuild3 False
    swModel.ClearSelection2 True

    result = swExt.SaveAs( _
        stepPath, _
        0, _
        1, _
        Nothing, _
        errors, _
        warnings)

    If Dir$(stepPath) <> "" Then

        If FileLen(stepPath) > 0 Then

            If result And errors = 0 Then

                MsgBox "STEP EXPORT - SUCCESS" & _
                    vbCrLf & "File: " & stepPath & _
                    vbCrLf & "Warnings: " & warnings

            Else

                MsgBox "STEP EXPORT - REVIEW REQUIRED" & _
                    vbCrLf & "File: " & stepPath & _
                    vbCrLf & "Errors: " & errors & _
                    vbCrLf & "Warnings: " & warnings

            End If

            Exit Sub

        End If

    End If

    MsgBox "STEP EXPORT FAILED" & _
        vbCrLf & "Errors: " & errors & _
        vbCrLf & "Warnings: " & warnings

    Exit Sub

Failed:

    MsgBox "STEP EXPORT ERROR" & _
        vbCrLf & Err.Number & ": " & Err.Description

End Sub


