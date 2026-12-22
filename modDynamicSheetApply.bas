Attribute VB_Name = "modDynamicSheetApply"

Option Explicit

Public Sub ApplyDynamicSheet()

    Dim swApp As Object
    Dim swModel As Object
    Dim swDrawing As Object
    Dim swSheet As Object

    Dim result As SheetSelectionResult

    Dim modelPath As String
    Dim drawingTemplate As String
    Dim formatFolders As String
    Dim formatPath As String

    Dim paperSizes As Variant
    Dim paperSize As Long

    Dim actualW As Double
    Dim actualH As Double
    Dim denominator As Double

    Dim ok As Boolean
    Dim report As String

    On Error GoTo Failed

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If Not CalculateDynamicSheet(swModel, result) Then
        Err.Raise 5, , "No suitable sheet found."
    End If

    modelPath = swModel.GetPathName

    If modelPath = "" Then
        Err.Raise 5, , "Save the part first."
    End If

    drawingTemplate = _
        swApp.GetUserPreferenceStringValue( _
        swDefaultTemplateDrawing)

    If Len(drawingTemplate) = 0 Then
        Err.Raise 5, , "Default drawing template not configured."
    End If

    If Dir(drawingTemplate) = "" Then
        Err.Raise 5, , "Drawing template not found."
    End If

    formatFolders = _
        swApp.GetUserPreferenceStringValue( _
        swFileLocationsSheetFormat)

    formatPath = FindNativeSheetFormat( _
        formatFolders, result.sheetName)

    If formatPath = "" Then
        Err.Raise 5, , _
            "Native sheet format not found: " & result.sheetName
    End If

    paperSizes = Array( _
        swDwgPaperAsize, _
        swDwgPaperBsize, _
        swDwgPaperCsize, _
        swDwgPaperDsize, _
        swDwgPaperEsize)

    paperSize = paperSizes(result.SheetIndex)

    denominator = 1# / result.ScaleFactor

    Set swDrawing = swApp.NewDocument( _
        drawingTemplate, paperSize, _
        result.WidthIn * 0.0254, _
        result.HeightIn * 0.0254)

    If swDrawing Is Nothing Then
        Err.Raise 5, , "Drawing creation failed."
    End If

    Set swSheet = swDrawing.GetCurrentSheet

    ok = swDrawing.SetupSheet5( _
        swSheet.GetName, _
        paperSize, _
        swDwgTemplateCustom, _
        1#, denominator, _
        False, _
        formatPath, _
        result.WidthIn * 0.0254, _
        result.HeightIn * 0.0254, _
        "Default", _
        True)

    If Not ok Then
        Err.Raise 5, , "Sheet setup failed."
    End If

    Set swSheet = swDrawing.GetCurrentSheet

    swSheet.GetSize actualW, actualH

    If Abs(actualW / 0.0254 - result.WidthIn) > 0.01 _
        Or Abs(actualH / 0.0254 - result.HeightIn) > 0.01 Then

        Err.Raise 5, , "Sheet size verification failed."

    End If

    swDrawing.SetUserPreferenceIntegerValue _
        swUnitSystem, swUnitSystem_IPS

    swDrawing.ForceRebuild3 False
    swDrawing.ViewZoomtofit2

    report = "DYNAMIC SHEET APPLICATION" & vbCrLf
    report = report & vbCrLf

    report = report & "Selected sheet: " & _
        result.sheetName & vbCrLf

    report = report & "Scale: 1:" & _
        Format(denominator, "0.##") & vbCrLf

    report = report & "Width: " & _
        Format(actualW / 0.0254, "0.000") & " in" & vbCrLf

    report = report & "Height: " & _
        Format(actualH / 0.0254, "0.000") & " in" & vbCrLf

    report = report & vbCrLf
    report = report & "Native format:" & vbCrLf
    report = report & formatPath & vbCrLf

    report = report & vbCrLf
    report = report & "SHEET SIZE VERIFICATION: PASSED"

    MsgBox report

PlaceDynamicViews swDrawing, modelPath, result

Exit Sub

Failed:

    MsgBox "DYNAMIC SHEET APPLICATION ERROR" & vbCrLf & _
        Err.Number & ": " & Err.Description

End Sub

Private Function FindNativeSheetFormat( _
    ByVal folders As String, _
    ByVal sheetName As String) As String

    Dim paths As Variant
    Dim folder As Variant
    Dim fileName As String
    Dim candidate As String
    Dim basePath As String

    fileName = LCase$(Right$(sheetName, 1)) & _
        " - landscape.slddrt"

    paths = Split(folders, ";")

    For Each folder In paths

        basePath = Trim$(CStr(folder))

        If Len(basePath) > 0 Then

            If Right$(basePath, 1) <> "\" Then
                basePath = basePath & "\"
            End If

            candidate = basePath & fileName

            If Dir(candidate) <> "" Then

                FindNativeSheetFormat = candidate
                Exit Function

            End If

        End If

    Next folder

End Function


