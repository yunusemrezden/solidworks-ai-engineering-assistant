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
Private mFound As String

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
    If Dir$(rootPath & "\specs\run_only.txt") <> "" Then
        ' Written by tools\make_bracket.py: run one spec
        fileName = Trim$(Replace(Replace(ReadTextFile( _
            rootPath & "\specs\run_only.txt"), vbCr, ""), vbLf, ""))
        Kill rootPath & "\specs\run_only.txt"
        If InStr(fileName, "\") > 0 Or InStr(fileName, "*") > 0 Or _
            LCase$(Right$(fileName, 5)) <> ".json" Then
            Err.Raise 5, , "Bad name in run_only.txt"
        End If
        ReDim names(0 To 0)
        names(0) = fileName
        nameCount = 1
        fileName = ""
    Else
        fileName = Dir$(rootPath & "\specs\*.json")
    End If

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
    Dim bent As Boolean
    Dim weld As Boolean
    Dim built As Boolean
    Dim startTime As Double
    Dim elapsed As Double

    startTime = Timer
    SMMeasured = blank
    SMParams = noParams
    partId = "UNKNOWN"
    outcome = "REJECTED"

    json = ReadTextFile(specPath)
    partId = SafeId(ReadText(json, "part_id"))

    If LCase$(ReadText(json, "part_type")) = "weldment" Then
        weld = True
        detail = RunWeldment(swApp, json, outPath & "\" & partId)
        outcome = WeldmentOutcome()
        If detail = "" Then detail = "Built. Run tools\verify_weldment.py"
        GoTo Finish
    End If

    TrayActive = False
    BBMeasCut = 0#
    BBMeasVolume = 0#
    If LCase$(ReadText(json, "part_type")) = "bent_bracket" Then
        bent = True
        guessed = LoadBentSpec(json)
    ElseIf LCase$(ReadText(json, "part_type")) = "tray" Then
        bent = True
        TrayActive = True
        guessed = LoadTraySpec(json)
    Else
        guessed = LoadSpec(json)
    End If

    If guessed <> "" Then
        outcome = "BLOCKED"
        detail = "Confirm guessed or scaled inputs first: " & guessed
        GoTo Finish
    End If

    If bent Then
        If TrayActive Then
            detail = CheckTray()
        Else
            detail = CheckBentBracket()
        End If
        If detail <> "" Then GoTo Finish

        outcome = "FAIL"
        If TrayActive Then
            built = BuildTray(swApp, specName, outPath & "\checks.csv")
        Else
            built = BuildBentBracket(swApp, specName, _
                outPath & "\checks.csv")
        End If
        If built Then
            SaveOutputs swApp, outPath & "\" & partId
            BBFailedChecks = ""
            If Not MeasureVolume(swApp) Then
                detail = "volume not measured"
                GoTo Finish
            End If
            detail = ExportFlatDxf(swApp, _
                outPath & "\" & partId & "_flat.dxf")
            If detail = "" And TrayActive Then
                detail = BuildTrayDrawing(swApp, partId, _
                    outPath & "\" & partId)
            ElseIf detail = "" Then
                detail = BuildBentDrawing(swApp, partId, _
                    outPath & "\" & partId)
            End If
            If detail = "" And BBFailedChecks <> "" Then
                detail = "Output does not match: " & BBFailedChecks
            End If
            If detail = "" Then
                outcome = "PASS"
                detail = "Model and drawing match the spec"
                If BendWarnings() <> "" Then
                    detail = detail & ". Bending: see warnings"
                End If
                WriteBendingRow outPath, specName
            End If
        Else
            detail = "Build or read-back check failed"
            If BBFailNote <> "" Then detail = detail & ": " & BBFailNote
            If BBFailedChecks <> "" Then
                detail = detail & ": " & BBFailedChecks
            End If
        End If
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

    ' The drawing first, then the part behind it
    CloseGeneratedPart swApp, outPath
    CloseGeneratedPart swApp, outPath

    elapsed = Timer - startTime
    If elapsed < 0# Then elapsed = elapsed + 86400#

    WriteResult outPath, specName, partId, outcome, detail, elapsed
    If weld Then
        AppendLine outPath & "\" & partId & "_report.md", _
            "# " & partId & ": " & outcome & vbCrLf & vbCrLf & detail
    ElseIf bent Then
        WriteBentReport outPath, partId, specName, outcome, detail
    Else
        WriteReport outPath, partId, outcome, detail
    End If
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
            Case "guessed", "scaled"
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
' BENT BRACKET SPEC
' ==========================================
Private Function ReadNumber( _
    ByVal json As String, _
    ByVal key As String, _
    ByRef guessed As String) As Double

    Dim text As String

    text = ReadField(json, key, "value")
    If Not IsPlainNumber(text) Then
        Err.Raise 5, , key & " is not a number."
    End If
    NoteStatus json, key, guessed
    ReadNumber = Val(text)
End Function

Private Sub NoteStatus( _
    ByVal json As String, _
    ByVal key As String, _
    ByRef guessed As String)

    Select Case LCase$(ReadField(json, key, "status"))
        Case "confirmed", "estimated"
        ' scaled: measured from a picture, never as good as a written size
        Case "guessed", "scaled"
            guessed = guessed & key & " "
        Case Else
            Err.Raise 5, , key & " has no valid status."
    End Select
End Sub

Private Function LoadBentSpec(ByVal json As String) As String
    Dim parts() As String
    Dim guessed As String
    Dim key As String
    Dim text As String
    Dim i As Long

    If LCase$(ReadText(json, "units")) <> "in" Then
        Err.Raise 5, , "Only inch specs are supported."
    End If

    BBThickness = ReadNumber(json, "thickness", guessed)
    BBRadius = ReadNumber(json, "inside_radius", guessed)
    BBKFactor = ReadNumber(json, "k_factor", guessed)
    BBWidth = ReadNumber(json, "width", guessed)

    ReadOptions json, guessed

    NoteStatus json, "legs", guessed
    parts = Split(ReadField(json, "legs", "value"), ",")
    BBLegCount = UBound(parts) + 1
    If BBLegCount < 2 Or BBLegCount > 20 Then
        Err.Raise 5, , "Use 2 to 20 legs."
    End If
    For i = 1 To BBLegCount
        text = Trim$(parts(i - 1))
        If Not IsPlainNumber(text) Then Err.Raise 5, , "Bad leg length."
        BBLeg(i) = Val(text)
    Next i

    NoteStatus json, "bends", guessed
    parts = Split(ReadField(json, "bends", "value"), ",")
    If UBound(parts) + 1 <> BBLegCount - 1 Then
        Err.Raise 5, , "Give one bend between each pair of legs."
    End If
    For i = 1 To BBLegCount - 1
        text = Trim$(parts(i - 1))
        If Not IsPlainNumber(Mid$(text, 2)) Then
            Err.Raise 5, , "Bends must look like +90 or -45."
        End If
        BBBend(i) = Val(Mid$(text, 2))
        If Left$(text, 1) = "-" Then
            BBBend(i) = -BBBend(i)
        ElseIf Left$(text, 1) <> "+" Then
            Err.Raise 5, , "Bends must look like +90 or -45."
        End If
    Next i

    text = ReadText(json, "hole_count")
    If Not IsPlainNumber(text) Then Err.Raise 5, , "Bad hole_count."
    If Val(text) > 20 Then Err.Raise 5, , "Use up to 20 holes."
    BBHoleCount = CLng(Val(text))

    For i = 1 To BBHoleCount
        key = "hole_" & i
        NoteStatus json, key, guessed
        BBHoleLeg(i) = CLng(HoleNumber(json, key, "leg"))
        BBHoleAlong(i) = HoleNumber(json, key, "along")
        BBHoleAcross(i) = HoleNumber(json, key, "across")
        BBHoleScrew(i) = ReadField(json, key, "screw")
        BBHoleFit(i) = LCase$(ReadField(json, key, "fit"))
        BBHoleFace(i) = UCase$(ReadField(json, key, "face"))

        BBHoleSunk(i) = False
        BBHoleAngle(i) = 0#
        BBSlotLength(i) = 0#
        BBSlotAcross(i) = False

        Select Case LCase$(ReadField(json, key, "head"))
            Case "plain"
            Case "slot"
                BBSlotLength(i) = HoleNumber(json, key, "length")
                If BBSlotLength(i) <= 0# Then
                    Err.Raise 5, , key & ": slot needs a length."
                End If
                Select Case LCase$(ReadField(json, key, "direction"))
                    Case "along"
                    Case "across"
                        BBSlotAcross(i) = True
                    Case Else
                        Err.Raise 5, , key & _
                            ": direction must be along or across."
                End Select
            Case "countersunk"
                BBHoleSunk(i) = True
                BBHoleAngle(i) = HoleNumber(json, key, "angle")
            Case Else
                Err.Raise 5, , key & ": head must be plain, countersunk or slot."
        End Select
    Next i

    LoadBentSpec = Trim$(guessed)
End Function

Private Function HasEntry( _
    ByVal json As String, _
    ByVal key As String) As Boolean

    HasEntry = (InStr(1, json, """" & key & """", vbBinaryCompare) > 0)
End Function

' Optional entries. Without a material there is no weight
' and no press brake estimate. Tolerances are never assumed.
Private Sub ReadOptions(ByVal json As String, ByRef guessed As String)
    BBMaterial = ""
    BBTolLinear = 0#
    BBTolAngle = 0#
    If HasEntry(json, "material") Then
        BBMaterial = UCase$(Trim$(ReadField(json, "material", "value")))
        NoteStatus json, "material", guessed
    End If
    If HasEntry(json, "tol_linear") Then
        BBTolLinear = ReadNumber(json, "tol_linear", guessed)
    End If
    If HasEntry(json, "tol_angle") Then
        BBTolAngle = ReadNumber(json, "tol_angle", guessed)
    End If
End Sub

Private Function LoadTraySpec(ByVal json As String) As String
    Dim guessed As String
    Dim parts() As String
    Dim key As String
    Dim text As String
    Dim i As Long

    If LCase$(ReadText(json, "units")) <> "in" Then
        Err.Raise 5, , "Only inch specs are supported."
    End If
    BBThickness = ReadNumber(json, "thickness", guessed)
    BBRadius = ReadNumber(json, "inside_radius", guessed)
    BBKFactor = ReadNumber(json, "k_factor", guessed)
    TrayLength = ReadNumber(json, "base_length", guessed)
    TrayWidth = ReadNumber(json, "base_width", guessed)
    ReadOptions json, guessed

    ' Corners: always an obround relief. 0.1 if not given.
    TrayRelief = 0.1
    TrayGap = 0.1
    If HasEntry(json, "relief") Then
        TrayRelief = ReadNumber(json, "relief", guessed)
    End If
    If HasEntry(json, "weld_gap") Then
        TrayGap = ReadNumber(json, "weld_gap", guessed)
    End If

    NoteStatus json, "flanges", guessed
    parts = Split(ReadField(json, "flanges", "value"), ",")
    If UBound(parts) <> 3 Then
        Err.Raise 5, , "Give four flange heights: front, right, back, left."
    End If
    For i = 1 To 4
        text = Trim$(parts(i - 1))
        If Not IsPlainNumber(text) Then Err.Raise 5, , "Bad flange height."
        TrayFlange(i) = Val(text)
    Next i

    text = ReadText(json, "hole_count")
    If Not IsPlainNumber(text) Then Err.Raise 5, , "Bad hole_count."
    If Val(text) > 20 Then Err.Raise 5, , "Use up to 20 holes."
    TrayHoleCount = CLng(Val(text))
    For i = 1 To TrayHoleCount
        key = "hole_" & i
        NoteStatus json, key, guessed
        TrayHoleX(i) = HoleNumber(json, key, "x")
        TrayHoleY(i) = HoleNumber(json, key, "y")
        TrayHoleScrew(i) = ReadField(json, key, "screw")
        TrayHoleFit(i) = LCase$(ReadField(json, key, "fit"))
        TraySlotLength(i) = 0#
        TraySlotAlongY(i) = False
        Select Case LCase$(ReadField(json, key, "head"))
            Case "plain"
            Case "slot"
                TraySlotLength(i) = HoleNumber(json, key, "length")
                Select Case LCase$(ReadField(json, key, "direction"))
                    Case "x"
                    Case "y"
                        TraySlotAlongY(i) = True
                    Case Else
                        Err.Raise 5, , key & ": direction must be x or y."
                End Select
            Case Else
                Err.Raise 5, , key & ": head must be plain or slot."
        End Select
    Next i
    LoadTraySpec = Trim$(guessed)
End Function

Private Function HoleNumber( _
    ByVal json As String, _
    ByVal key As String, _
    ByVal field As String) As Double

    Dim text As String

    text = ReadField(json, key, field)
    If Not IsPlainNumber(text) Then
        Err.Raise 5, , key & " " & field & " is not a number."
    End If
    HoleNumber = Val(text)
End Function

Private Sub WriteBentReport( _
    ByVal outPath As String, _
    ByVal partId As String, _
    ByVal specName As String, _
    ByVal outcome As String, _
    ByVal detail As String)

    Dim path As String
    Dim lineText As String
    Dim cells() As String
    Dim i As Long
    Dim f As Integer

    path = outPath & "\" & partId & "_report.md"
    AppendLine path, "# " & partId & ": " & outcome
    AppendLine path, ""
    AppendLine path, detail
    AppendLine path, ""

    If outcome = "PASS" Or outcome = "FAIL" Then
        If Not TrayActive Then
            For i = 1 To BBHoleCount
                AppendLine path, "- " & HoleNote(i)
            Next i
            AppendLine path, ""
        End If
        AppendLine path, "| Check | Expected | Measured in CAD | Result |"
        AppendLine path, "|---|---|---|---|"

        If Dir$(outPath & "\checks.csv") <> "" Then
            f = FreeFile
            Open outPath & "\checks.csv" For Input As #f
            Do While Not EOF(f)
                Line Input #f, lineText
                cells = Split(lineText, ",")
                If cells(0) = specName Then
                    AppendLine path, "| " & cells(1) & " | " & _
                        cells(2) & " | " & cells(3) & " | " & cells(4) & " |"
                End If
            Loop
            Close #f
        End If
        AppendLine path, ""
    End If

    If outcome = "PASS" Then WriteBendingReport path

    AppendLine path, "Not checked: strength, collisions with the " & _
        "press brake, bend order. An engineer must approve before " & _
        "fabrication."
End Sub

' For tools\verify_results.py
Private Sub WriteBendingRow( _
    ByVal outPath As String, _
    ByVal specName As String)

    Dim i As Long

    If Not MaterialKnown() Then Exit Sub
    For i = 1 To BBLegCount - 1
        AppendLine outPath & "\bending.csv", specName & "," & i & "," & _
            Num5(PartWeight()) & "," & Num5(DieOpening()) & "," & _
            Num5(AirBendRadius()) & "," & Num5(BendTons()) & "," & _
            Num5(NeededLeg(i)) & "," & Num5(AvailableLeg(i)) & "," & _
            Num5(SpringbackLow(i)) & "," & _
            Num5(SpringbackHigh(i)) & "," & _
            CountLines(BendWarnings())
    Next i
End Sub

Private Function Num5(ByVal x As Double) As String
    Num5 = Replace(Format(x, "0.00000"), ",", ".")
End Function

Private Function CountLines(ByVal text As String) As Long
    CountLines = UBound(Split(text & " ", vbCrLf))
End Function

Private Sub WriteBendingReport(ByVal path As String)
    Dim lines() As String
    Dim i As Long

    AppendLine path, "## Material and press brake estimate"
    AppendLine path, ""
    AppendLine path, "- Cut length: " & Format(BBMeasCut, "0.0") & _
        " in, measured in the DXF"
    If Not MaterialKnown() Then
        AppendLine path, "- Material not specified: no weight and no " & _
            "press brake estimate"
        AppendLine path, ""
        Exit Sub
    End If

    AppendLine path, "- Material: " & BBMaterial
    AppendLine path, "- Weight: " & Format(PartWeight(), "0.00") & _
        " lb, from the volume of the CAD model"
    AppendLine path, "- Die opening: " & Format(DieOpening(), "0.0###") & _
        " in, which gives an inside radius of about " & _
        Format(AirBendRadius(), "0.000") & " in"
    AppendLine path, "- Force: about " & Format(BendTons(), "0.0") & _
        " US tons for " & IIf(TrayActive, "the longest", "each") & " bend"

    lines = Split(BendWarnings(), vbCrLf)
    For i = 0 To UBound(lines)
        If lines(i) <> "" Then AppendLine path, "- WARNING: " & lines(i)
    Next i
    If BendWarnings() = "" Then AppendLine path, "- No warnings"
    AppendLine path, ""
    AppendLine path, "| Bend | Bend angle | Springback, about | " & _
        "First try, bend to |"
    AppendLine path, "|---|---|---|---|"
    For i = 1 To BBLegCount - 1
        AppendLine path, "| " & i & " | " & Abs(BBBend(i)) & " | " & _
            Format(SpringbackLow(i), "0.0") & " to " & _
            Format(SpringbackHigh(i), "0.0") & " | " & _
            Format(BendTarget(i), "0.0") & " |"
    Next i
    AppendLine path, ""
    AppendLine path, "Air bending rules of thumb. Check them " & _
        "against your own tooling and press brake data."
    AppendLine path, ""
End Sub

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

' ==========================================
' TEST 026A - WRONG EXPECTATIONS MUST FAIL
' Builds B-001 once. Each case then changes one
' expected value. The case passes only if exactly
' the right checks report a mismatch.
' ==========================================
Public Sub TEST_026A()
    On Error GoTo Failed

    Dim swApp As Object
    Dim rootPath As String
    Dim outPath As String
    Dim logPath As String
    Dim json As String
    Dim i As Long
    Dim failures As Long
    Dim caseName As String
    Dim wanted As String
    Dim accepted As Boolean
    Dim ok As Boolean

    Set swApp = Application.SldWorks
    TrayActive = False
    rootPath = ProjectRoot(swApp)
    If Dir$(rootPath & "\output", vbDirectory) = "" Then
        MkDir rootPath & "\output"
    End If
    outPath = rootPath & "\output\" & _
        Format(Now, "yyyymmdd_hhnnss") & "_TEST_026A"
    MkDir outPath
    logPath = outPath & "\test_log.txt"

    If swApp.GetDocumentCount > 0 Then
        AppendLine logPath, "STOPPED: close all documents first."
        Exit Sub
    End If

    json = ReadTextFile(rootPath & "\specs\B-001.json")
    LoadBentSpec json
    If CheckBentBracket() <> "" Then Err.Raise 5, , "B-001 rejected"

    ok = BuildBentBracket(swApp, "BUILD", outPath & "\checks.csv")
    AppendLine logPath, "Correct values accepted: " & _
        IIf(ok, "PASS", "FAIL " & BBFailedChecks & " " & BBFailNote)
    If Not ok Then
        failures = failures + 1
        GoTo Finish
    End If

    For i = 1 To 10
        ' Start each case from the correct spec
        LoadBentSpec json
        If CheckBentBracket() <> "" Then Err.Raise 5, , "B-001 rejected"

        Select Case i
            Case 1
                caseName = "Last leg 0.1 longer"
                BBLeg(4) = BBLeg(4) + 0.1
                wanted = "leg_4_length folded_y flat_large"
            Case 2
                caseName = "Part 0.1 wider"
                BBWidth = BBWidth + 0.1
                wanted = "folded_width flat_middle"
            Case 3
                caseName = "Hole 1 moved 0.005 along"
                BBHoleAlong(1) = BBHoleAlong(1) + 0.005
                wanted = "hole_1_along"
            Case 4
                caseName = "Hole 3 moved 0.005 across"
                BBHoleAcross(3) = BBHoleAcross(3) + 0.005
                wanted = "hole_3_across"
            Case 5
                caseName = "Hole 5 moved 0.5"
                BBHoleAlong(5) = BBHoleAlong(5) - 0.5
                wanted = "(hole 5 not found in model)"
            Case 6
                caseName = "Hole 3 diameter 0.005 larger"
                ExpectOtherHole 3, 0.005, 0#
                wanted = "hole_3_diameter"
            Case 7
                caseName = "Countersink 1 diameter 0.005 larger"
                ExpectOtherHole 1, 0#, 0.005
                wanted = "hole_1_sink_diameter"
            Case 8
                caseName = "Countersink 2 at 90 degrees"
                BBHoleAngle(2) = 90#
                wanted = "hole_2_sink_angle"
            Case 9
                caseName = "K-factor 0.40"
                BBKFactor = 0.4
                wanted = "k_factor flat_large"
            Case 10
                caseName = "Inside radius 0.01 larger"
                BBRadius = BBRadius + 0.01
                wanted = "inside_radius flat_large"
        End Select

        mFound = ""
        accepted = RecheckNamed(swApp)
        ok = (Not accepted) And (mFound = wanted)
        If Not ok Then failures = failures + 1

        AppendLine logPath, caseName & ": " & _
            IIf(ok, "PASS", "FAIL") & _
            " | wanted " & wanted & " | found " & mFound
    Next i

    LoadBentSpec json
    If CheckBentBracket() <> "" Then Err.Raise 5, , "B-001 rejected"
    ok = RecheckBentBracket(swApp)
    If Not ok Then failures = failures + 1
    AppendLine logPath, "Correct values accepted again: " & _
        IIf(ok, "PASS", "FAIL " & BBFailedChecks & " " & BBFailNote)

Finish:
    On Error GoTo LogOnly
    CloseGeneratedPart swApp, outPath
    AppendLine logPath, "TEST 026A - " & _
        IIf(failures = 0, "PASS", "FAIL, " & failures & " case(s)")
    Exit Sub

Failed:
    AppendLine logPath, "Error " & Err.Number & ": " & Err.Description
    failures = failures + 1
    Resume Finish

LogOnly:
    AppendLine logPath, "TEST 026A - FAIL while closing: " & _
        Err.Description
End Sub

' Mismatched checks, or in brackets the reason the
' comparison could not be finished
Private Function RecheckNamed(ByVal swApp As Object) As Boolean
    RecheckNamed = RecheckBentBracket(swApp)
    mFound = BBFailedChecks
    If BBFailNote <> "" Then
        mFound = Trim$(mFound & " (" & BBFailNote & ")")
    End If
End Function

' ==========================================
' TEST 026B - THE SAME IDEA FOR SLOTS (B-005)
' ==========================================
Public Sub TEST_026B()
    On Error GoTo Failed

    Dim swApp As Object
    Dim rootPath As String
    Dim outPath As String
    Dim logPath As String
    Dim json As String
    Dim i As Long
    Dim failures As Long
    Dim caseName As String
    Dim wanted As String
    Dim accepted As Boolean
    Dim ok As Boolean

    Set swApp = Application.SldWorks
    TrayActive = False
    rootPath = ProjectRoot(swApp)
    If Dir$(rootPath & "\output", vbDirectory) = "" Then
        MkDir rootPath & "\output"
    End If
    outPath = rootPath & "\output\" & _
        Format(Now, "yyyymmdd_hhnnss") & "_TEST_026B"
    MkDir outPath
    logPath = outPath & "\test_log.txt"

    If swApp.GetDocumentCount > 0 Then
        AppendLine logPath, "STOPPED: close all documents first."
        Exit Sub
    End If

    json = ReadTextFile(rootPath & "\specs\B-005.json")
    LoadBentSpec json
    If CheckBentBracket() <> "" Then Err.Raise 5, , "B-005 rejected"

    ok = BuildBentBracket(swApp, "BUILD", outPath & "\checks.csv")
    AppendLine logPath, "Correct values accepted: " & _
        IIf(ok, "PASS", "FAIL " & BBFailedChecks & " " & BBFailNote)
    If Not ok Then
        failures = failures + 1
        GoTo Finish
    End If

    For i = 1 To 5
        LoadBentSpec json
        If CheckBentBracket() <> "" Then Err.Raise 5, , "B-005 rejected"

        Select Case i
            Case 1
                caseName = "Slot 1 length 0.005 longer"
                BBSlotLength(1) = BBSlotLength(1) + 0.005
                wanted = "hole_1_slot_length"
            Case 2
                ' Same overall length, so only the width differs
                caseName = "Slot 1 width 0.005 larger"
                ExpectOtherHole 1, 0.005, 0#
                wanted = "hole_1_slot_width"
            Case 3
                caseName = "Slot 2 moved 0.005 along"
                BBHoleAlong(2) = BBHoleAlong(2) + 0.005
                wanted = "hole_2_along"
            Case 4
                caseName = "Slot 3 turned 90 degrees"
                BBSlotAcross(3) = Not BBSlotAcross(3)
                wanted = "(slot 3 not found in model)"
            Case 5
                caseName = "Slot 3 expected as a round hole"
                BBSlotLength(3) = 0#
                wanted = "(hole 3 not found in model)"
        End Select

        mFound = ""
        accepted = RecheckNamed(swApp)
        ok = (Not accepted) And (mFound = wanted)
        If Not ok Then failures = failures + 1

        AppendLine logPath, caseName & ": " & _
            IIf(ok, "PASS", "FAIL") & _
            " | wanted " & wanted & " | found " & mFound
    Next i

Finish:
    On Error GoTo LogOnly
    CloseGeneratedPart swApp, outPath
    AppendLine logPath, "TEST 026B - " & _
        IIf(failures = 0, "PASS", "FAIL, " & failures & " case(s)")
    Exit Sub

Failed:
    AppendLine logPath, "Error " & Err.Number & ": " & Err.Description
    failures = failures + 1
    Resume Finish

LogOnly:
    AppendLine logPath, "TEST 026B - FAIL while closing: " & _
        Err.Description
End Sub

' ==========================================
' TEST 026C - WRONG BEND ANGLES (B-008)
' ==========================================
Public Sub TEST_026C()
    On Error GoTo Failed

    Dim swApp As Object
    Dim rootPath As String
    Dim outPath As String
    Dim logPath As String
    Dim json As String
    Dim i As Long
    Dim failures As Long
    Dim caseName As String
    Dim wanted As String
    Dim accepted As Boolean
    Dim ok As Boolean

    Set swApp = Application.SldWorks
    TrayActive = False
    rootPath = ProjectRoot(swApp)
    If Dir$(rootPath & "\output", vbDirectory) = "" Then
        MkDir rootPath & "\output"
    End If
    outPath = rootPath & "\output\" & _
        Format(Now, "yyyymmdd_hhnnss") & "_TEST_026C"
    MkDir outPath
    logPath = outPath & "\test_log.txt"

    If swApp.GetDocumentCount > 0 Then
        AppendLine logPath, "STOPPED: close all documents first."
        Exit Sub
    End If

    json = ReadTextFile(rootPath & "\specs\B-008.json")
    LoadBentSpec json
    If CheckBentBracket() <> "" Then Err.Raise 5, , "B-008 rejected"

    ok = BuildBentBracket(swApp, "BUILD", outPath & "\checks.csv")
    AppendLine logPath, "Correct values accepted: " & _
        IIf(ok, "PASS", "FAIL " & BBFailedChecks & " " & BBFailNote)
    If Not ok Then
        failures = failures + 1
        GoTo Finish
    End If

    For i = 1 To 3
        LoadBentSpec json
        If CheckBentBracket() <> "" Then Err.Raise 5, , "B-008 rejected"

        ' Only the expected angle changes. The flat length
        ' depends on it, so that check must object as well.
        Select Case i
            Case 1
                caseName = "Bend 1 at 45.5 instead of 45"
                BBBend(1) = 45.5
                wanted = "bend_1_angle"
            Case 2
                caseName = "Bend 2 in the wrong direction"
                BBBend(2) = 45#
                wanted = "bend_2_angle"
            Case 3
                caseName = "Bend 3 given as the inside angle"
                BBBend(3) = 120#
                wanted = "bend_3_angle"
        End Select

        mFound = ""
        accepted = RecheckNamed(swApp)
        ok = (Not accepted) And InStr(mFound, wanted) > 0 And _
            InStr(mFound, "flat_large") > 0
        If Not ok Then failures = failures + 1

        AppendLine logPath, caseName & ": " & _
            IIf(ok, "PASS", "FAIL") & _
            " | wanted " & wanted & " flat_large | found " & mFound
    Next i

Finish:
    On Error GoTo LogOnly
    CloseGeneratedPart swApp, outPath
    AppendLine logPath, "TEST 026C - " & _
        IIf(failures = 0, "PASS", "FAIL, " & failures & " case(s)")
    Exit Sub

Failed:
    AppendLine logPath, "Error " & Err.Number & ": " & Err.Description
    failures = failures + 1
    Resume Finish

LogOnly:
    AppendLine logPath, "TEST 026C - FAIL while closing: " & _
        Err.Description
End Sub

' ==========================================
' TEST 027 - WRONG EXPECTATIONS FOR A TRAY (T-001)
' ==========================================
Public Sub TEST_027()
    On Error GoTo Failed

    Dim swApp As Object
    Dim rootPath As String
    Dim outPath As String
    Dim logPath As String
    Dim json As String
    Dim i As Long
    Dim failures As Long
    Dim caseName As String
    Dim wanted As String
    Dim accepted As Boolean
    Dim ok As Boolean

    Set swApp = Application.SldWorks
    rootPath = ProjectRoot(swApp)
    outPath = rootPath & "\output\" & _
        Format(Now, "yyyymmdd_hhnnss") & "_TEST_027"
    MkDir outPath
    logPath = outPath & "\test_log.txt"
    If swApp.GetDocumentCount > 0 Then
        AppendLine logPath, "STOPPED: close all documents first."
        Exit Sub
    End If

    json = ReadTextFile(rootPath & "\specs\T-001.json")
    TrayActive = True
    LoadTraySpec json
    If CheckTray() <> "" Then Err.Raise 5, , "T-001 rejected"
    ok = BuildTray(swApp, "BUILD", outPath & "\checks.csv")
    AppendLine logPath, "Correct values accepted: " & _
        IIf(ok, "PASS", "FAIL " & BBFailedChecks & " " & BBFailNote)
    If Not ok Then
        failures = failures + 1
        GoTo Finish
    End If

    For i = 1 To 8
        LoadTraySpec json
        If CheckTray() <> "" Then Err.Raise 5, , "T-001 rejected"
        Select Case i
            Case 1
                caseName = "Tray 0.005 longer"
                TrayLength = TrayLength + 0.005
                wanted = "folded_length"
            Case 2
                caseName = "Tray 0.005 wider"
                TrayWidth = TrayWidth + 0.005
                wanted = "folded_width"
            Case 3
                caseName = "Right flange 0.005 higher"
                TrayFlange(2) = TrayFlange(2) + 0.005
                wanted = "flange_2_height"
            Case 4
                caseName = "Weld gap 0.105 instead of 0.1"
                TrayGap = 0.105
                wanted = "corner_1_weld_gap"
            Case 5
                caseName = "Relief 0.105 instead of 0.1"
                TrayRelief = 0.105
                wanted = "corner_1_relief_width"
            Case 6
                caseName = "Hole 1 moved 0.005"
                TrayHoleX(1) = TrayHoleX(1) + 0.005
                wanted = "hole_1_x"
            Case 7
                caseName = "Hole 2 for a 5/16 screw"
                TrayHoleScrew(2) = "5/16"
                wanted = "hole_2_diameter"
            Case 8
                caseName = "K-factor 0.40"
                BBKFactor = 0.4
                wanted = "k_factor"
        End Select

        BBFailNote = ""
        accepted = ReadBackTray(swApp)
        mFound = Trim$(BBFailedChecks & " " & BBFailNote)
        ok = (Not accepted) And InStr(mFound, wanted) > 0
        If Not ok Then failures = failures + 1
        AppendLine logPath, caseName & ": " & IIf(ok, "PASS", "FAIL") & _
            " | wanted " & wanted & " | found " & mFound
    Next i

Finish:
    On Error GoTo LogOnly
    CloseGeneratedPart swApp, outPath
    TrayActive = False
    AppendLine logPath, "TEST 027 - " & _
        IIf(failures = 0, "PASS", "FAIL, " & failures & " case(s)")
    Exit Sub

Failed:
    AppendLine logPath, "Error " & Err.Number & ": " & Err.Description
    failures = failures + 1
    Resume Finish

LogOnly:
    AppendLine logPath, "TEST 027 - FAIL while closing: " & Err.Description
End Sub

' ==========================================
' TEST 028 - WRONG VALUES IN A WELDED ASSEMBLY (W-005)
' One run without a fault has to pass, then each fault
' has to stop the run before a part or drawing is saved
' ==========================================
Public Sub TEST_028()
    On Error GoTo Failed

    Dim swApp As Object
    Dim rootPath As String
    Dim outPath As String
    Dim logPath As String
    Dim basePath As String
    Dim json As String
    Dim i As Long
    Dim failures As Long
    Dim caseName As String
    Dim wanted As String
    Dim found As String
    Dim ok As Boolean

    Set swApp = Application.SldWorks
    rootPath = ProjectRoot(swApp)
    outPath = rootPath & "\output\" & _
        Format(Now, "yyyymmdd_hhnnss") & "_TEST_028"
    MkDir outPath
    logPath = outPath & "\test_log.txt"
    If swApp.GetDocumentCount > 0 Then
        AppendLine logPath, "STOPPED: close all documents first."
        Exit Sub
    End If
    json = ReadTextFile(rootPath & "\specs\W-005.json")

    For i = 0 To 6
        Select Case i
            Case 0
                caseName = "Correct values"
                wanted = ""
            Case 1
                caseName = "Wrong total quantity"
                wanted = "TOTAL is '9*9 =81'"
            Case 2
                caseName = "Profile deleted"
                wanted = "PROFILE is ''"
            Case 3
                caseName = "Wrong material"
                wanted = "MATERIAL NAME is '304'"
            Case 4
                caseName = "A plate built as a plain solid"
                wanted = "plate 6 has no flat pattern"
            Case 5
                caseName = "Flat pattern 0.02 longer than the cut list says"
                wanted = "and not 20.0200"
            Case 6
                caseName = "Wrong part name"
                wanted = "NAME is 'W-005-99'"
        End Select

        basePath = outPath & "\W-005_CASE_" & i
        SetWeldmentFault i
        found = RunWeldment(swApp, json, basePath)
        If i = 0 Then
            ok = (found = "" And Dir$(basePath & ".pdf") <> "")
        Else
            ok = (InStr(found, wanted) > 0 And _
                Dir$(basePath & ".SLDPRT") = "" And _
                Dir$(basePath & ".pdf") = "")
        End If
        If Not ok Then failures = failures + 1
        AppendLine logPath, caseName & ": " & IIf(ok, "PASS", "FAIL") & _
            " | wanted " & wanted & " | found " & found
        CloseGeneratedPart swApp, outPath
        CloseGeneratedPart swApp, outPath
    Next i

    AppendLine logPath, "TEST 028 - " & _
        IIf(failures = 0, "PASS", "FAIL, " & failures & " case(s)")
    Exit Sub

Failed:
    AppendLine logPath, "Error " & Err.Number & ": " & Err.Description
    AppendLine logPath, "TEST 028 - FAIL"
End Sub
