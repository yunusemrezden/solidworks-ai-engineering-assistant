Attribute VB_Name = "modSpecRunner"
Option Explicit

' ==========================================
' SPEC RUNNER V1.0
' specs\*.json -> CAD model -> measured report
'
' No dialogs: every result goes to output\.
' Stops at once if any document is open, so it
' can never act on somebody's working file.
' ==========================================

Private Const FIELD_LIST As String = _
    "base_length,base_width,thickness,inside_radius," & _
    "k_factor,flange_length,bend_angle"

Private mStatus(0 To 6) As String
Private mSource(0 To 6) As String

Public Sub RunAllSpecs()
    On Error GoTo Failed

    Dim swApp As Object
    Dim rootPath As String
    Dim outPath As String
    Dim fileName As String
    Dim names() As String
    Dim nameCount As Long
    Dim i As Long

    Set swApp = Application.SldWorks

    rootPath = ProjectRoot(swApp)

    If Dir$(rootPath & "\output", vbDirectory) = "" Then
        MkDir rootPath & "\output"
    End If

    outPath = rootPath & "\output\" & Format(Now, "yyyymmdd_hhnnss")
    MkDir outPath

    If swApp.GetDocumentCount > 0 Then
        AppendLine outPath & "\run_log.txt", _
            "STOPPED: close all documents first. Nothing was changed."
        AppendLine rootPath & "\output\LAST_RUN.txt", _
            outPath & " STOPPED"
        Exit Sub
    End If

    ' Read all names first: Dir$ is used again later
    fileName = Dir$(rootPath & "\specs\*.json")
    Do While fileName <> ""
        ReDim Preserve names(0 To nameCount)
        names(nameCount) = fileName
        nameCount = nameCount + 1
        fileName = Dir$
    Loop

    AppendLine outPath & "\results.csv", _
        "spec,part_id,outcome,detail," & FIELD_LIST & _
        ",folded_x,folded_y,folded_z,flat_x,flat_y,flat_z," & _
        "measured_thickness,measured_radius,measured_k," & _
        "measured_angle,seconds"

    For i = 0 To nameCount - 1
        RunOneSpec swApp, rootPath & "\specs\" & names(i), _
            names(i), outPath
    Next i

    AppendLine outPath & "\run_log.txt", _
        "COMPLETE: " & nameCount & " specs"
    AppendLine rootPath & "\output\LAST_RUN.txt", _
        outPath & " COMPLETE"
    Exit Sub

Failed:
    Debug.Print "RUNNER ERROR: " & Err.Number & " " & Err.Description
    If outPath <> "" Then
        AppendLine outPath & "\run_log.txt", _
            "RUNNER ERROR: " & Err.Number & " " & Err.Description
    End If
End Sub

' ==========================================
' ONE SPEC
' ==========================================
Private Sub RunOneSpec( _
    ByVal swApp As Object, _
    ByVal specPath As String, _
    ByVal specName As String, _
    ByVal outPath As String)

    On Error GoTo Failed

    Dim blank As SheetMetalMeasurements
    Dim noParams As SheetMetalParameters
    Dim json As String
    Dim partId As String
    Dim outcome As String
    Dim detail As String
    Dim guessed As String
    Dim startTime As Double
    Dim elapsed As Double

    startTime = Timer
    SMMeasured = blank
    SMParams = noParams
    partId = "UNKNOWN"
    outcome = "REJECTED"

    json = ReadTextFile(specPath)
    partId = SafeId(ReadText(json, "part_id"))
    guessed = LoadSpec(json)

    If guessed <> "" Then
        outcome = "BLOCKED"
        detail = "Confirm guessed inputs first: " & guessed
        GoTo Finish
    End If

    If Not ValidateEngineeringParameters() Then
        detail = "Input outside the supported range"
        GoTo Finish
    End If

    outcome = "FAIL"

    If RunSheetMetalEngine() Then
        SaveOutputs swApp, outPath & "\" & partId
        outcome = "PASS"
        detail = "Measured geometry matches the spec"
    Else
        detail = "Build or read-back check failed"
    End If

Finish:
    On Error GoTo ReportFailed

    CloseGeneratedPart swApp, outPath

    elapsed = Timer - startTime
    If elapsed < 0# Then elapsed = elapsed + 86400#

    WriteResult outPath, specName, partId, outcome, detail, elapsed
    WriteReport outPath, partId, outcome, detail
    AppendLine outPath & "\run_log.txt", _
        specName & " | " & partId & " | " & outcome & " | " & detail
    Exit Sub

Failed:
    detail = "Error " & Err.Number & ": " & Err.Description
    Resume Finish

ReportFailed:
    AppendLine outPath & "\run_log.txt", specName & _
        " | REPORT ERROR " & Err.Number & ": " & Err.Description
End Sub

' ==========================================
' LOAD SPEC, RETURN NAMES OF GUESSED INPUTS
' ==========================================
Private Function LoadSpec(ByVal json As String) As String
    Dim fields() As String
    Dim values(0 To 6) As Double
    Dim text As String
    Dim i As Long

    If LCase$(ReadText(json, "units")) <> "in" Then
        Err.Raise 5, , "Only inch specs are supported."
    End If
    If LCase$(ReadText(json, "part_type")) <> "l_bracket" Then
        Err.Raise 5, , "Only l_bracket is supported."
    End If

    fields = Split(FIELD_LIST, ",")

    For i = 0 To 6
        text = ReadField(json, fields(i), "value")
        If Not IsPlainNumber(text) Then
            Err.Raise 5, , fields(i) & " is not a number."
        End If
        values(i) = Val(text)

        mSource(i) = ReadField(json, fields(i), "source")
        mStatus(i) = LCase$(ReadField(json, fields(i), "status"))

        Select Case mStatus(i)
            Case "confirmed", "estimated"
            Case "guessed"
                LoadSpec = LoadSpec & fields(i) & " "
            Case Else
                Err.Raise 5, , fields(i) & " has no valid status."
        End Select
    Next i

    LoadDefaultSheetMetalParameters

    With SMParams
        .BaseLength = values(0)
        .BaseWidth = values(1)
        .thickness = values(2)
        .insideRadius = values(3)
        .OutsideRadius = values(3) + values(2)
        .KFactor = values(4)
        .FlangeLength = values(5)
        .BendAngle = values(6)
        .ExpectedFlangeCount = 1
    End With

    LoadSpec = Trim$(LoadSpec)
End Function

' ==========================================
' MINIMAL READER FOR THE FIXED SPEC FORMAT
' ==========================================
Private Function ReadField( _
    ByVal json As String, _
    ByVal key As String, _
    ByVal field As String) As String

    Dim p As Long
    Dim b As Long
    Dim e As Long

    p = InStr(1, json, """" & key & """", vbBinaryCompare)
    If p = 0 Then Err.Raise 5, , "Missing input: " & key

    b = InStr(p, json, "{")
    e = InStr(p, json, "}")
    If b = 0 Or e < b Then Err.Raise 5, , "Bad input: " & key

    ReadField = ReadText(Mid$(json, b, e - b + 1), field)
End Function

Private Function ReadText( _
    ByVal block As String, _
    ByVal key As String) As String

    Dim p As Long
    Dim e As Long
    Dim rest As String

    p = InStr(1, block, """" & key & """", vbBinaryCompare)
    If p = 0 Then Err.Raise 5, , "Missing entry: " & key

    p = InStr(p + Len(key) + 2, block, ":")
    If p = 0 Then Err.Raise 5, , "Bad entry: " & key

    rest = Mid$(block, p + 1)
    rest = Replace(rest, vbCr, " ")
    rest = Replace(rest, vbLf, " ")
    rest = Replace(rest, vbTab, " ")
    rest = LTrim$(rest)

    If Left$(rest, 1) = """" Then
        e = InStr(2, rest, """")
        If e = 0 Then Err.Raise 5, , "Bad entry: " & key
        ReadText = Mid$(rest, 2, e - 2)
    Else
        e = 1
        Do While e <= Len(rest)
            If InStr(",}", Mid$(rest, e, 1)) > 0 Then Exit Do
            e = e + 1
        Loop
        ReadText = Trim$(Left$(rest, e - 1))
    End If
End Function

Private Function IsPlainNumber(ByVal text As String) As Boolean
    Dim i As Long
    Dim dots As Long

    If text = "" Or text = "." Then Exit Function

    For i = 1 To Len(text)
        If Mid$(text, i, 1) = "." Then
            dots = dots + 1
        ElseIf InStr("0123456789", Mid$(text, i, 1)) = 0 Then
            Exit Function
        End If
    Next i

    IsPlainNumber = (dots <= 1)
End Function

Private Function SafeId(ByVal text As String) As String
    Dim i As Long

    If text = "" Or Len(text) > 40 Then
        Err.Raise 5, , "part_id is missing or too long."
    End If

    For i = 1 To Len(text)
        If Not Mid$(text, i, 1) Like "[A-Za-z0-9_-]" Then
            Err.Raise 5, , "part_id may use letters, digits, _ and -."
        End If
    Next i

    SafeId = text
End Function

' ==========================================
' FILES
' ==========================================
Private Function ProjectRoot(ByVal swApp As Object) As String
    Dim macroPath As String
    Dim p As Long

    macroPath = swApp.GetCurrentMacroPathName
    p = InStrRev(macroPath, "\")
    If p = 0 Then Err.Raise 5, , "Macro path not available."

    macroPath = Left$(macroPath, p - 1)
    ProjectRoot = Left$(macroPath, InStrRev(macroPath, "\") - 1)

    If Dir$(ProjectRoot & "\specs", vbDirectory) = "" Then
        Err.Raise 5, , "specs folder not found: " & ProjectRoot
    End If
End Function

Private Function ReadTextFile(ByVal path As String) As String
    Dim f As Integer
    Dim text As String

    f = FreeFile
    Open path For Binary Access Read As #f
    text = Space$(LOF(f))
    Get #f, , text
    Close #f

    ReadTextFile = text
End Function

Private Sub AppendLine(ByVal path As String, ByVal text As String)
    Dim f As Integer

    f = FreeFile
    Open path For Append As #f
    Print #f, text
    Close #f
End Sub

Private Sub SaveOutputs(ByVal swApp As Object, ByVal basePath As String)
    Dim swModel As Object

    Set swModel = swApp.ActiveDoc
    SaveOne swModel, basePath & ".SLDPRT"
    SaveOne swModel, basePath & ".step"
End Sub

Private Sub SaveOne(ByVal swModel As Object, ByVal path As String)
    Dim errors As Long
    Dim warnings As Long
    Dim result As Boolean

    If Dir$(path) <> "" Then Err.Raise 5, , "File exists: " & path

    result = swModel.Extension.SaveAs( _
        path, 0, 1, Nothing, errors, warnings)

    If Not result Or errors <> 0 Then
        Err.Raise 5, , "Save failed (" & errors & "): " & path
    End If
    If Dir$(path) = "" Then Err.Raise 5, , "File not written: " & path
End Sub

' Closes only a part made by this run: unsaved, or
' saved inside this run's output folder.
Private Sub CloseGeneratedPart( _
    ByVal swApp As Object, _
    ByVal outPath As String)

    Dim swModel As Object
    Dim path As String

    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then Exit Sub

    path = swModel.GetPathName
    If path = "" Or _
        LCase$(Left$(path, Len(outPath))) = LCase$(outPath) Then
        swApp.CloseDoc swModel.GetTitle
    End If
End Sub

' ==========================================
' RESULTS
' ==========================================
Private Function N5(ByVal value As Double) As String
    N5 = Format(value, "0.00000")
End Function

Private Sub WriteResult( _
    ByVal outPath As String, _
    ByVal specName As String, _
    ByVal partId As String, _
    ByVal outcome As String, _
    ByVal detail As String, _
    ByVal elapsed As Double)

    AppendLine outPath & "\results.csv", _
        specName & "," & partId & "," & outcome & "," & _
        Replace(detail, ",", ";") & "," & _
        N5(SMParams.BaseLength) & "," & N5(SMParams.BaseWidth) & "," & _
        N5(SMParams.thickness) & "," & N5(SMParams.insideRadius) & "," & _
        N5(SMParams.KFactor) & "," & N5(SMParams.FlangeLength) & "," & _
        N5(SMParams.BendAngle) & "," & _
        N5(SMMeasured.FoldedX) & "," & N5(SMMeasured.FoldedY) & "," & _
        N5(SMMeasured.FoldedZ) & "," & N5(SMMeasured.FlatX) & "," & _
        N5(SMMeasured.FlatY) & "," & N5(SMMeasured.FlatZ) & "," & _
        N5(SMMeasured.thickness) & "," & _
        N5(SMMeasured.insideRadius) & "," & _
        N5(SMMeasured.KFactor) & "," & N5(SMMeasured.BendAngle) & "," & _
        Format(elapsed, "0.00")
End Sub

Private Sub WriteReport( _
    ByVal outPath As String, _
    ByVal partId As String, _
    ByVal outcome As String, _
    ByVal detail As String)

    Dim path As String
    Dim fields() As String
    Dim i As Long

    path = outPath & "\" & partId & "_report.md"
    fields = Split(FIELD_LIST, ",")

    AppendLine path, "# " & partId & ": " & outcome
    AppendLine path, ""
    AppendLine path, detail
    AppendLine path, ""

    If outcome = "PASS" Or outcome = "FAIL" Then
        AppendLine path, "| Input | Status | Source |"
        AppendLine path, "|---|---|---|"
        For i = 0 To 6
            AppendLine path, "| " & fields(i) & " | " & _
                mStatus(i) & " | " & mSource(i) & " |"
        Next i

        AppendLine path, ""
        AppendLine path, "| Check | Expected | Measured in CAD |"
        AppendLine path, "|---|---|---|"
        ReportRow path, "Folded length (in)", _
            SMParams.BaseLength, SMMeasured.FoldedX
        ReportRow path, "Folded width (in)", _
            SMParams.BaseWidth, SMMeasured.FoldedY
        ReportRow path, "Folded height (in)", _
            SMParams.FlangeLength + SMParams.thickness, _
            SMMeasured.FoldedZ
        ReportRow path, "Flat length (in)", _
            SMParams.BaseLength, SMMeasured.FlatX
        ReportRow path, "Flat width (in)", _
            SMMeasured.ExpectedFlatY, SMMeasured.FlatY
        ReportRow path, "Thickness (in)", _
            SMParams.thickness, SMMeasured.thickness
        ReportRow path, "Inside radius (in)", _
            SMParams.insideRadius, SMMeasured.insideRadius
        ReportRow path, "K-factor", _
            SMParams.KFactor, SMMeasured.KFactor
        ReportRow path, "Bend angle (deg)", _
            SMParams.BendAngle, SMMeasured.BendAngle
        AppendLine path, ""
    End If

    AppendLine path, "Not checked: material, strength, tooling, " & _
        "springback. An engineer must approve before fabrication."
End Sub

Private Sub ReportRow( _
    ByVal path As String, _
    ByVal label As String, _
    ByVal expected As Double, _
    ByVal measured As Double)

    AppendLine path, "| " & label & " | " & _
        N5(expected) & " | " & N5(measured) & " |"
End Sub
