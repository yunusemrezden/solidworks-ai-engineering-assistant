Attribute VB_Name = "modBuildDrawing"

Option Explicit

Dim swApp As Object
Dim swModel As Object
Dim swDrawing As Object
Dim swView As Object
Dim swSheet As Object

Dim modelPath As String
Dim sheetWidth As Double
Dim sheetHeight As Double
Dim result As Boolean

Public Sub BuildDrawing()

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "Open a part first."
        Exit Sub
    End If

    If swModel.GetType <> 1 Then
        MsgBox "Active document must be a part."
        Exit Sub
    End If

    modelPath = swModel.GetPathName

    If modelPath = "" Then
        MsgBox "Save the part before running."
        Exit Sub
    End If

    
' Get default drawing template
Dim drawingTemplate As String

drawingTemplate = swApp.GetUserPreferenceStringValue( _
    swDefaultTemplateDrawing)

If drawingTemplate = "" Then
    MsgBox "Default drawing template not found."
    Exit Sub
End If

' Create drawing from template
Set swDrawing = swApp.NewDocument( _
    drawingTemplate, 0, 0, 0)


    If swDrawing Is Nothing Then
        MsgBox "Drawing creation failed."
        Exit Sub
    End If

    ' Create standard third-angle views
    result = swDrawing.Create3rdAngleViews2(modelPath)

    If result = False Then
        MsgBox "Standard views failed."
        Exit Sub
    End If

    ' Read drawing sheet dimensions
    Set swSheet = swDrawing.GetCurrentSheet

    swSheet.GetSize sheetWidth, sheetHeight

    ' Create isometric view
    Set swView = swDrawing.CreateDrawViewFromModelView3( _
        modelPath, "*Isometric", _
        sheetWidth * 0.78, _
        sheetHeight * 0.78, 0)

    If swView Is Nothing Then
        MsgBox "Standard views OK. Isometric failed."
        Exit Sub
    End If

    swDrawing.ForceRebuild3 False
    swDrawing.ViewZoomtofit2

    MsgBox "AI TEST 003 - SUCCESS!"

End Sub


