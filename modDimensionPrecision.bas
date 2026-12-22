Attribute VB_Name = "modDimensionPrecision"

Option Explicit

Public Sub DimensionPrecision()

    Dim swApp As Object
    Dim swModel As Object
    Dim swView As Object
    Dim swDispDim As Object

    Dim status As Long
    Dim total As Long
    Dim updated As Long
    Dim Failed As Long
    Dim precision As Long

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

        Set swDispDim = _
            swView.GetFirstDisplayDimension5

        Do While Not swDispDim Is Nothing

            total = total + 1

            ' Set primary precision to 3
            ' Preserve other precision settings

            status = swDispDim.SetPrecision2( _
                3, -1, -1, -1)

            precision = _
                swDispDim.GetPrimaryPrecision2

            If status = 0 And precision = 3 Then

                updated = updated + 1

            Else

                Failed = Failed + 1

            End If

            Set swDispDim = swDispDim.GetNext5

        Loop

        Set swView = swView.GetNextView

    Loop

    swModel.ForceRebuild3 False
    swModel.GraphicsRedraw2

    MsgBox "PRECISION VERIFICATION" & vbCrLf & _
        "Dimensions found: " & total & vbCrLf & _
        "Dimensions updated: " & updated & vbCrLf & _
        "Failed: " & Failed

End Sub


