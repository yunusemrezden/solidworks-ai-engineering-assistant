Attribute VB_Name = "modDocumentPrecision"

Option Explicit

Public Sub DocumentPrecision()

    Dim swApp As Object
    Dim swModel As Object
    Dim swExt As Object

    Dim result As Boolean
    Dim precision As Long

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then Exit Sub

    If swModel.GetType <> 3 Then
        MsgBox "Open a drawing first."
        Exit Sub
    End If

    Set swExt = swModel.Extension

    result = swExt.SetUserPreferenceInteger( _
        swDetailingLinearDimPrecision, _
        swDetailingNoOptionSpecified, 3)

    precision = swExt.GetUserPreferenceInteger( _
        swDetailingLinearDimPrecision, _
        swDetailingNoOptionSpecified)

    swModel.ForceRebuild3 False
    swModel.GraphicsRedraw2

    MsgBox "DRAWING PRECISION" & vbCrLf & _
        "Setting updated: " & result & vbCrLf & _
        "Decimal places: " & precision

End Sub


