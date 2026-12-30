Attribute VB_Name = "modDrawing"
Option Explicit

' ==========================================
' DRAWING AND FLAT PATTERN DXF V1.0
' Works on the saved bent bracket. The dimensions
' are real SOLIDWORKS dimensions between model
' edges. Each value is read back and compared with
' the spec, like every other check.
' ==========================================

Private Const IN_M As Double = 0.0254
Private Const SHEET_W As Double = 0.4318
Private Const SHEET_H As Double = 0.2794

' Top of the information box, metre
Private Const INFO_TOP As Double = 0.064
Private Const TOL_M As Double = 0.000003

Private mStep As String

' Some SOLIDWORKS calls return 1 for True. In VBA, Not 1
' is -2, which counts as True, so this module compares
' with False and never writes Not before an API call.

' ==========================================
' FLAT PATTERN DXF (cut lines and etched bend marks)
' ==========================================
Public Function ExportFlatDxf( _
    ByVal swApp As Object, _
    ByVal dxfPath As String) As String

    Dim swModel As SldWorks.ModelDoc2
    Dim swPart As SldWorks.PartDoc
    Dim result As Boolean

    Set swModel = swApp.ActiveDoc
    Set swPart = swModel

    result = swPart.ExportToDWG2(dxfPath, swModel.GetPathName, _
        1, True, Empty, False, False, 5, Empty)

    If result = False Or Dir$(dxfPath) = "" Then
        ExportFlatDxf = "flat pattern DXF was not written"
        Exit Function
    End If
    ExportFlatDxf = EtchBendLines(dxfPath)
End Function

' SOLIDWORKS writes the bend lines on the cut layer. They
' are removed, like the outer circles of countersinks, which
' a laser would cut as large holes. Every UP bend gets
' short yellow marks on layer ETCH. The holes and bend lines must be where they
' were calculated, seen from the etched face. If they are
' mirrored, the sheet is turned over.
Private Function EtchBendLines(ByVal dxfPath As String) As String
    Dim v As Variant
    Dim i As Long
    Dim k As Long
    Dim n As Long
    Dim mark As Long
    Dim last As Long
    Dim first As Long
    Dim units As Double
    Dim handle As Long
    Dim handleAt As Long
    Dim inside As Boolean
    Dim hasLayer As Boolean
    Dim kind() As String
    Dim atItem() As Long
    Dim bendNo() As Long
    Dim p() As Double
    Dim low As Double
    Dim high As Double
    Dim result As String

    On Error GoTo Failed

    mStep = "read DXF"
    v = Split(Replace(ReadDxf(dxfPath), vbCrLf, vbLf), vbLf)
    last = UBound(v) - 1
    units = 1#
    ReDim kind(0 To last)
    ReDim atItem(0 To last)
    ReDim p(0 To last, 1 To 4)

    For i = 0 To last - 1 Step 2
        Select Case Trim$(v(i))
        Case "9"
            If v(i + 1) = "$HANDSEED" Then handleAt = i + 3
            If v(i + 1) = "$INSUNITS" Then
                If Val(v(i + 3)) = 4 Then units = 25.4
                If Val(v(i + 3)) = 5 Then units = 2.54
                If Val(v(i + 3)) = 6 Then units = 0.0254
            End If
        Case "2"
            If i > 0 Then
                If Trim$(v(i - 1)) = "SECTION" Then
                    inside = (v(i + 1) = "ENTITIES")
                ElseIf v(i + 1) = "ETCH" Then
                    hasLayer = True
                End If
            End If
        Case "0"
            If inside And v(i + 1) <> "ENDSEC" Then
                n = n + 1
                kind(n) = v(i + 1)
                atItem(n) = i
                If kind(n) <> "LINE" And kind(n) <> "ARC" And _
                    kind(n) <> "CIRCLE" Then
                    EtchBendLines = "unknown DXF item " & kind(n)
                    Exit Function
                End If
            ElseIf inside Then
                atItem(n + 1) = i
                inside = False
            End If
        Case "10"
            If inside Then p(n, 1) = Val(v(i + 1)) / units
        Case "20"
            If inside Then p(n, 2) = Val(v(i + 1)) / units
        Case "11"
            If inside Then p(n, 3) = Val(v(i + 1)) / units
        Case "21"
            If inside Then p(n, 4) = Val(v(i + 1)) / units
        Case "40"
            ' A circle has no second point: keep its radius there
            If inside Then p(n, 3) = Val(v(i + 1)) / units
        End Select
    Next i

    If handleAt = 0 Or n = 0 Then
        EtchBendLines = "flat pattern DXF could not be read"
        Exit Function
    End If
    If Not hasLayer Then
        EtchBendLines = "the DXF has no ETCH layer"
        Exit Function
    End If

    mStep = "find holes and bends in DXF"
    ReDim bendNo(1 To n)
    If Not MatchFlat(kind, p, n, bendNo) Then
        ' Turn the sheet over within the same outline
        low = 1E+30
        high = -1E+30
        For k = 1 To n
            If kind(k) = "LINE" Then
                If p(k, 2) < low Then low = p(k, 2)
                If p(k, 4) < low Then low = p(k, 4)
                If p(k, 2) > high Then high = p(k, 2)
                If p(k, 4) > high Then high = p(k, 4)
            End If
        Next k
        For k = 1 To n
            TurnItem v, atItem(k), atItem(k + 1), (low + high) * units
            p(k, 2) = low + high - p(k, 2)
            p(k, 4) = low + high - p(k, 4)
        Next k
        If Not MatchFlat(kind, p, n, bendNo) Then
            EtchBendLines = "holes or bend lines in the DXF " & _
                "are not where expected"
            Exit Function
        End If
    End If

    mStep = "DXF handles"
    handle = HexNumber(Trim$(v(handleAt)))
    For k = 1 To n
        If bendNo(k) <> 0 Then
            result = result & JoinLines(v, first, atItem(k) - 1)
            first = atItem(k + 1)
            If MarkedBend(bendNo(k)) Then
                For mark = 1 To EtchMarkCount(LineLength(p, k))
                    result = result & EtchMark(v, atItem(k), _
                        first - 1, p, k, mark, units, handle)
                    If mark > 1 Then handle = handle + 1
                Next mark
            End If
        End If
    Next k
    result = result & JoinLines(v, first, last)

    ' The seed must stay above every handle in the file
    i = InStr(result, "$HANDSEED")
    k = InStr(i, result, Trim$(v(handleAt)) & vbCrLf)
    result = Left$(result, k - 1) & Hex$(handle) & _
        Mid$(result, k + Len(Trim$(v(handleAt))))
    mStep = "cut length"
    BBMeasCut = 0#
    For k = 1 To n
        If kind(k) = "LINE" And bendNo(k) = 0 Then
            BBMeasCut = BBMeasCut + _
                Sqr((p(k, 3) - p(k, 1)) ^ 2 + (p(k, 4) - p(k, 2)) ^ 2)
        ElseIf bendNo(k) = 0 Then
            BBMeasCut = BBMeasCut + ArcLength(v, atItem(k), _
                atItem(k + 1)) / units
        End If
    Next k
    If TrayActive Then
        RecordCheck "cut_length", TrayCutLength(), BBMeasCut
    Else
        RecordCheck "cut_length", ExpectedCutLength(), BBMeasCut
    End If

    mStep = "write DXF"
    WriteDxf dxfPath, result
    Exit Function

Failed:
    EtchBendLines = "DXF step " & mStep & ": " & Err.Description
End Function

Private Function ArcLength( _
    ByVal v As Variant, _
    ByVal first As Long, _
    ByVal nextItem As Long) As Double

    Dim i As Long
    Dim radius As Double
    Dim a1 As Double
    Dim a2 As Double

    a2 = 360#
    For i = first + 2 To nextItem - 1 Step 2
        Select Case Trim$(v(i))
        Case "40"
            radius = Val(v(i + 1))
        Case "50"
            a1 = Val(v(i + 1))
        Case "51"
            a2 = Val(v(i + 1))
        End Select
    Next i
    If a2 <= a1 Then a2 = a2 + 360#
    ArcLength = radius * (a2 - a1) * 3.14159265358979 / 180#
End Function

Private Function HexNumber(ByVal text As String) As Long
    Dim i As Long

    For i = 1 To Len(text)
        HexNumber = HexNumber * 16 + _
            InStr("0123456789ABCDEF", UCase$(Mid$(text, i, 1))) - 1
    Next i
End Function

Private Function MarkedBend(ByVal number As Long) As Boolean
    If number <= 0 Then Exit Function
    MarkedBend = True
    If Not TrayActive Then MarkedBend = BendIsUp(number)
End Function

Private Function ReadDxf(ByVal path As String) As String
    Dim f As Integer
    Dim text As String

    f = FreeFile
    Open path For Binary Access Read As #f
    text = Space$(LOF(f))
    Get #f, , text
    Close #f
    ReadDxf = text
End Function

Private Sub WriteDxf(ByVal path As String, ByVal text As String)
    Dim f As Integer

    Kill path
    f = FreeFile
    Open path For Output As #f
    Print #f, text;
    Close #f
End Sub

' Mirror one item: every y, and the angles of an arc
Private Sub TurnItem( _
    ByRef v As Variant, _
    ByVal first As Long, _
    ByVal nextItem As Long, _
    ByVal total As Double)

    Dim i As Long
    Dim startAt As Long
    Dim a As Double

    For i = first + 2 To nextItem - 1 Step 2
        Select Case Trim$(v(i))
        Case "20", "21"
            v(i + 1) = DxfNumber(total - Val(v(i + 1)))
        Case "50"
            startAt = i + 1
        Case "51"
            a = Val(v(startAt))
            v(startAt) = DxfNumber(360# - Val(v(i + 1)))
            v(i + 1) = DxfNumber(360# - a)
        End Select
    Next i
End Sub

Private Function JoinLines( _
    ByVal v As Variant, _
    ByVal first As Long, _
    ByVal last As Long) As String

    Dim part() As String
    Dim i As Long

    If last < first Then Exit Function
    ReDim part(first To last)
    For i = first To last
        part(i) = v(i)
    Next i
    JoinLines = Join(part, vbCrLf) & vbCrLf
End Function

' One mark, copied from the bend line it replaces
Private Function EtchMark( _
    ByVal v As Variant, _
    ByVal first As Long, _
    ByVal last As Long, _
    ByRef p() As Double, _
    ByVal k As Long, _
    ByVal mark As Long, _
    ByVal units As Double, _
    ByVal handle As Long) As String

    Dim i As Long
    Dim s1 As Double
    Dim s2 As Double
    Dim size As Double
    Dim value As String

    size = LineLength(p, k)
    s1 = EtchStart(mark, size) / size
    s2 = (EtchStart(mark, size) + ETCH_LENGTH) / size

    For i = first To last - 1 Step 2
        value = v(i + 1)
        Select Case Trim$(v(i))
            Case "5"
                If mark > 1 Then value = Hex$(handle)
            Case "8": value = "ETCH"
            Case "62": value = "     2"
            Case "10": value = DxfNumber((p(k, 1) + s1 * (p(k, 3) - p(k, 1))) * units)
            Case "20": value = DxfNumber((p(k, 2) + s1 * (p(k, 4) - p(k, 2))) * units)
            Case "11": value = DxfNumber((p(k, 1) + s2 * (p(k, 3) - p(k, 1))) * units)
            Case "21": value = DxfNumber((p(k, 2) + s2 * (p(k, 4) - p(k, 2))) * units)
        End Select

        ' 420 is a true colour and would override yellow
        If Trim$(v(i)) <> "420" Then
            EtchMark = EtchMark & v(i) & vbCrLf & value & vbCrLf
        End If
    Next i
End Function

Private Function LineLength(ByRef p() As Double, ByVal k As Long) As Double
    LineLength = Sqr((p(k, 3) - p(k, 1)) ^ 2 + (p(k, 4) - p(k, 2)) ^ 2)
End Function

Private Function DxfNumber(ByVal x As Double) As String
    DxfNumber = Replace(Format(x, "0.0000000000"), ",", ".")
End Function

' Finds the sheet in the DXF as seen from the etched face.
' bendNo tells which bend a line is, 0 for a cut line, -1 for
' the outer circle of a countersink, which must not be cut.
Private Function MatchFlat( _
    ByRef kind() As String, _
    ByRef p() As Double, _
    ByVal n As Long, _
    ByRef bendNo() As Long) As Boolean

    Dim axis As Long
    Dim other As Long
    Dim turned As Long
    Dim k As Long
    Dim c As Long
    Dim lo(1 To 2) As Double
    Dim hi(1 To 2) As Double
    Dim s As Double
    Dim t As Double

    If TrayActive Then
        MatchFlat = MatchTrayFlat(kind, p, n, bendNo)
        Exit Function
    End If

    lo(1) = 1E+30: lo(2) = 1E+30
    hi(1) = -1E+30: hi(2) = -1E+30
    For k = 1 To n
        If kind(k) = "LINE" Then
            For c = 1 To 4
                axis = (c - 1) Mod 2 + 1
                If p(k, c) < lo(axis) Then lo(axis) = p(k, c)
                If p(k, c) > hi(axis) Then hi(axis) = p(k, c)
            Next c
        End If
    Next k

    For axis = 1 To 2
        other = 3 - axis
        If Abs(hi(axis) - lo(axis) - ExpectedFlatLength()) < 0.0001 _
            And Abs(hi(other) - lo(other) - BBWidth) < 0.0001 Then
            For turned = 0 To 1
                ' s and t: directions of along and across. From
                ' the B side, across lies right of along.
                s = 1# - 2# * turned
                t = -s
                If axis = 2 Then t = s
                If FlatIsFlipped() Then t = -t

                If FlatFits(kind, p, n, bendNo, axis, _
                    IIf(s > 0#, lo(axis), hi(axis)), s, _
                    IIf(t > 0#, lo(other), hi(other)), t) Then
                    MatchFlat = True
                    Exit Function
                End If
            Next turned
        End If
    Next axis
End Function

Private Function FlatFits( _
    ByRef kind() As String, _
    ByRef p() As Double, _
    ByVal n As Long, _
    ByRef bendNo() As Long, _
    ByVal axis As Long, _
    ByVal start As Double, _
    ByVal s As Double, _
    ByVal edge As Double, _
    ByVal t As Double) As Boolean

    Dim i As Long
    Dim k As Long
    Dim h As Long
    Dim e As Long
    Dim ends As Long
    Dim found As Boolean
    Dim shape As String
    Dim place As Double
    Dim across As Double
    Dim half As Double

    For k = 1 To n
        bendNo(k) = 0
    Next k

    For i = 1 To BBLegCount - 1
        place = start + s * BendLineAlong(i)
        found = False
        For k = 1 To n
            If kind(k) = "LINE" Then
                If Abs(p(k, axis) - place) < 0.0001 And _
                    Abs(p(k, axis + 2) - place) < 0.0001 And _
                    Abs(Abs(p(k, 3 - axis) - p(k, 5 - axis)) _
                    - BBWidth) < 0.0001 Then
                    bendNo(k) = i
                    found = True
                End If
            End If
        Next k
        If Not found Then Exit Function
    Next i

    For h = 1 To BBHoleCount
        ends = 1
        shape = "CIRCLE"
        half = 0#
        If BBSlotLength(h) > 0# Then
            ends = 2
            shape = "ARC"
            half = (BBSlotLength(h) - BBMeasSize(h)) / 2#
        End If
        For e = 1 To ends
            place = FlatAlong(h)
            across = BBHoleAcross(h)
            If BBSlotAcross(h) Then
                across = across + (2 * e - 3) * half
            Else
                place = place + (2 * e - 3) * half
            End If
            found = False
            For k = 1 To n
                If kind(k) = shape Then
                    If Abs(p(k, axis) - start - s * place) < 0.0001 And _
                        Abs(p(k, 3 - axis) - edge - t * across) _
                        < 0.0001 Then
                        If shape = "ARC" Then
                            found = True
                        ElseIf Abs(p(k, 3) - BBMeasSize(h) / 2#) _
                            < 0.0001 Then
                            found = True
                        ElseIf BBHoleSunk(h) Then
                            bendNo(k) = -1
                        End If
                    End If
                End If
            Next k
            If Not found Then Exit Function
        Next e
    Next h
    FlatFits = True
End Function

' ==========================================
' DRAWING, returns "" or what went wrong
' ==========================================
Public Function BuildBentDrawing( _
    ByVal swApp As Object, _
    ByVal partId As String, _
    ByVal basePath As String) As String

    On Error GoTo Failed

    Dim swModel As SldWorks.ModelDoc2
    Dim swDraw As SldWorks.DrawingDoc
    Dim swFront As SldWorks.View
    Dim swTop As SldWorks.View
    Dim swIso As SldWorks.View
    Dim swFlat As SldWorks.View
    Dim template As String
    Dim partPath As String
    Dim ratio As Long
    Dim oldInput As Boolean
    Dim inputChanged As Boolean
    Dim vOutline As Variant
    Dim problem As String

    mStep = "open template"
    partPath = basePath & ".SLDPRT"
    template = swApp.GetUserPreferenceStringValue(swDefaultTemplateDrawing)
    If template = "" Then
        BuildBentDrawing = "no default drawing template"
        Exit Function
    End If

    Set swModel = swApp.NewDocument(template, 12, SHEET_W, SHEET_H)
    If swModel Is Nothing Then
        BuildBentDrawing = "drawing was not created"
        Exit Function
    End If
    Set swDraw = swModel

    ' Plain sheet: no company title block from the template
    mStep = "sheet setup"
    ratio = DrawingRatio()
    swDraw.SetupSheet5 swDraw.GetCurrentSheet.GetName, 12, 13, _
        1, ratio, False, "", SHEET_W, SHEET_H, "", True

    oldInput = swApp.GetUserPreferenceToggle(swInputDimValOnCreate)
    swApp.SetUserPreferenceToggle swInputDimValOnCreate, False
    inputChanged = True

    mStep = "views"
    Set swFront = swDraw.CreateDrawViewFromModelView3( _
        partPath, "*Front", 0.11, 0.09, 0)
    Set swTop = swDraw.CreateDrawViewFromModelView3( _
        partPath, "*Top", 0.11, 0.2, 0)
    Set swIso = swDraw.CreateDrawViewFromModelView3( _
        partPath, "*Isometric", 0.32, 0.19, 0)
    Set swFlat = swDraw.CreateFlatPatternViewFromModelView3( _
        partPath, "", 0.32, 0.11, 0, False, FlatIsFlipped())

    If swFront Is Nothing Or swTop Is Nothing Or _
        swIso Is Nothing Or swFlat Is Nothing Then
        problem = "a view was not created"
        GoTo Finish
    End If

    swFront.ScaleRatio = RatioArray(ratio)
    swTop.ScaleRatio = RatioArray(ratio)
    swIso.ScaleRatio = RatioArray(ratio * 2)
    If BBHoleCount > 7 Then swIso.SetVisible False, True
    swFlat.ScaleRatio = RatioArray(ratio)
    swModel.ForceRebuild3 False

    ' Flat pattern level, with leg 1 on the left
    mStep = "turn flat view"
    LevelFlatView swApp, swModel, swFlat
    problem = CheckFlatFace(swApp, swFlat)
    If problem <> "" Then GoTo Finish

    mStep = "leg dimensions"
    problem = DimensionLegs(swApp, swModel, swDraw, swFront)
    If problem <> "" Then GoTo Finish

    mStep = "angle dimensions"
    problem = DimensionAngles(swApp, swModel, swDraw, swFront)
    If problem <> "" Then GoTo Finish

    mStep = "width dimension"
    problem = DimensionWidth(swModel, swDraw, swTop)
    If problem <> "" Then GoTo Finish

    mStep = "flat dimensions"
    problem = DimensionFlat(swModel, swDraw, swFlat)
    If problem <> "" Then GoTo Finish

    mStep = "hole numbers"
    problem = NumberFlatHoles(swApp, swModel, swFlat)
    If problem <> "" Then GoTo Finish

    mStep = "etch marks"
    problem = DrawEtchMarks(swApp, swModel, swFlat, ratio)
    If problem <> "" Then GoTo Finish

    mStep = "table"
    problem = HoleTable(swDraw)
    If problem <> "" Then GoTo Finish

    mStep = "notes"
    vOutline = swFront.GetOutline
    AddNote swModel, "SIDE VIEW", vOutline(0), vOutline(1) - 0.02
    vOutline = swTop.GetOutline
    AddNote swModel, "TOP VIEW", vOutline(0), vOutline(1) - 0.004
    vOutline = swFlat.GetOutline
    AddNote swModel, "FLAT PATTERN", vOutline(0), vOutline(1) - 0.006
    AddNote swModel, PartNotes(partId, ratio), 0.235, _
        INFO_TOP - 0.0051 * InfoRows() - 0.003

    mStep = "information box"
    problem = InfoTable(swDraw)
    If problem <> "" Then GoTo Finish

    mStep = "title block"
    problem = TitleBlock(swDraw, partId)
    If problem <> "" Then GoTo Finish

    mStep = "border"
    DrawBox swModel, ratio, 0.01, 0.01, SHEET_W - 0.01, SHEET_H - 0.01
    DrawBox swModel, ratio, 0.23, 0.01, SHEET_W - 0.01, INFO_TOP

    mStep = "save"
    swModel.ClearSelection2 True
    swModel.ForceRebuild3 False
    swModel.ViewZoomtofit2
    problem = SaveDrawing(swModel, basePath & ".SLDDRW")
    If problem = "" Then problem = SaveDrawing(swModel, basePath & ".pdf")

Finish:
    If inputChanged Then
        swApp.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
    End If
    BuildBentDrawing = problem
    Exit Function

Failed:
    problem = "drawing step " & mStep & ": " & Err.Description
    Resume Finish
End Function

Private Function RatioArray(ByVal ratio As Long) As Variant
    Dim r(0 To 1) As Double

    r(0) = 1#
    r(1) = ratio
    RatioArray = r
End Function

' 1:1, 1:2, 1:3 ... until every view fits its area
Private Function DrawingRatio() As Long
    Dim sizeX As Double
    Dim sizeY As Double
    Dim flatL As Double
    Dim r As Long

    BentEnvelope sizeX, sizeY
    flatL = ExpectedFlatLength()
    r = 1

    Do While sizeX * IN_M / r > 0.14 Or sizeY * IN_M / r > 0.075 Or _
        BBWidth * IN_M / r > 0.06 Or flatL * IN_M / r > 0.16
        r = r + 1
        If r > 100 Then Exit Do
    Loop

    DrawingRatio = r
End Function

Private Function ViewEdges(ByVal swView As SldWorks.View) As Variant
    Dim vComps As Variant

    vComps = swView.GetVisibleComponents
    If IsArray(vComps) Then
        ViewEdges = swView.GetVisibleEntities2(vComps(LBound(vComps)), 1)
    Else
        ViewEdges = swView.GetVisibleEntities2(Nothing, 1)
    End If
End Function

Private Function EdgeEnds( _
    ByVal swEdge As SldWorks.Edge, _
    ByRef a As Variant, _
    ByRef b As Variant) As Boolean

    Dim swCurve As SldWorks.Curve
    Dim swV1 As SldWorks.Vertex
    Dim swV2 As SldWorks.Vertex

    Set swCurve = swEdge.GetCurve
    If swCurve Is Nothing Then Exit Function
    If swCurve.IsLine = False Then Exit Function
    Set swV1 = swEdge.GetStartVertex
    Set swV2 = swEdge.GetEndVertex
    If swV1 Is Nothing Or swV2 Is Nothing Then Exit Function

    a = swV1.GetPoint
    b = swV2.GetPoint
    EdgeEnds = True
End Function

' Dimension between two edges. Returns the measured
' value in inch, or -1 when it was not created.
Private Function AddDim( _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swDraw As SldWorks.DrawingDoc, _
    ByVal swView As SldWorks.View, _
    ByVal edge1 As Object, _
    ByVal edge2 As Object, _
    ByVal x As Double, _
    ByVal y As Double) As Double

    AddDim = RawDim(swModel, swDraw, swView, edge1, edge2, x, y)
    If AddDim > 0# Then AddDim = AddDim / IN_M
End Function

' The same in SOLIDWORKS units: metre or radian
Private Function RawDim( _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swDraw As SldWorks.DrawingDoc, _
    ByVal swView As SldWorks.View, _
    ByVal edge1 As Object, _
    ByVal edge2 As Object, _
    ByVal x As Double, _
    ByVal y As Double) As Double

    Dim swDisp As SldWorks.DisplayDimension
    Dim swDim As SldWorks.Dimension
    Dim swAnn As SldWorks.Annotation

    RawDim = -1#
    swDraw.ActivateView swView.Name
    swModel.ClearSelection2 True

    If swView.SelectEntity(edge1, False) = False Then Exit Function
    If swView.SelectEntity(edge2, True) = False Then Exit Function

    Set swDisp = swModel.AddDimension2(x, y, 0#)
    If swDisp Is Nothing Then Exit Function

    swDisp.SetPrecision3 3, 3, 3, 3
    Set swAnn = swDisp.GetAnnotation
    swAnn.Color = 0
    Set swDim = swDisp.GetDimension2(0)
    RawDim = Abs(swDim.SystemValue)
    swModel.ClearSelection2 True
End Function

' ==========================================
' SIDE VIEW: one dimension for each leg.
' A leg runs between the side A lines of its two
' neighbours, or to the end of the sheet.
' ==========================================
Private Function DimensionLegs( _
    ByVal swApp As Object, _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swDraw As SldWorks.DrawingDoc, _
    ByVal swView As SldWorks.View) As String

    Dim vEdges As Variant
    Dim leg As Long
    Dim edge1 As Object
    Dim edge2 As Object
    Dim px As Double
    Dim py As Double
    Dim dx As Double
    Dim dy As Double
    Dim sx As Double
    Dim sy As Double
    Dim offset As Double
    Dim nx As Double
    Dim ny As Double
    Dim away As Double
    Dim crowd As Double
    Dim half As Double
    Dim caption As String
    Dim minX As Double
    Dim minY As Double
    Dim sizeX As Double
    Dim sizeY As Double
    Dim value As Double

    BentEnvelope sizeX, sizeY
    BentCorner minX, minY
    vEdges = ViewEdges(swView)
    If Not IsArray(vEdges) Then
        DimensionLegs = "side view has no edges"
        Exit Function
    End If

    For leg = 1 To BBLegCount
        LegGeometry leg, px, py, dx, dy

        SheetPoint swApp, swView, px + dx * BBLeg(leg) / 2#, _
            py + dy * BBLeg(leg) / 2#, sx, sy

        ' Side of the leg that faces away from the middle
        nx = dy
        ny = -dx
        away = nx * (px + dx * BBLeg(leg) / 2# - minX - sizeX / 2#) + _
            ny * (py + dy * BBLeg(leg) / 2# - minY - sizeY / 2#)
        If away < -0.001 Or (away < 0.001 And nx + ny < 0#) Then
            nx = -nx
            ny = -ny
        End If

        ' The number goes to the side opposite to (nx, ny). Keep
        ' it away from the angles, which sit inside the bends.
        crowd = 0#
        If leg > 1 Then crowd = Crowding(leg - 1)
        If leg < BBLegCount Then crowd = crowd + Crowding(leg)
        If crowd * (ny * dx - nx * dy) < -0.001 Then
            nx = -nx
            ny = -ny
        End If

        caption = "L" & leg

        If SquareNeighbours(leg) Then
            If leg = 1 Then
                Set edge1 = EndEdge(vEdges, 1, 0#)
            Else
                Set edge1 = SideAEdge(vEdges, leg - 1)
            End If
            If leg = BBLegCount Then
                Set edge2 = EndEdge(vEdges, leg, BBLeg(leg))
            Else
                Set edge2 = SideAEdge(vEdges, leg + 1)
            End If
            If edge1 Is Nothing Or edge2 Is Nothing Then
                DimensionLegs = "edges for leg " & leg & " not found"
                Exit Function
            End If

            offset = 0.012 + 0.009 * Abs(dy)
            value = AddDim(swModel, swDraw, swView, edge1, edge2, _
                sx + nx * offset, sy + ny * offset)
            If value < 0# Then
                DimensionLegs = "dimension for leg " & leg & " failed"
                Exit Function
            End If
            RecordCheck "drawing_leg_" & leg, BBLeg(leg), value
        End If

        ' A note is placed by its upper left corner
        half = 0.0011 * Len(caption)
        offset = 0.006 + half * Abs(nx)
        AddNote swModel, caption, sx - nx * offset - half, _
            sy - ny * offset + 0.0015 + 0.0065 * Abs(dy)
    Next leg
End Function

' Positive if an angle dimension sits left of the legs
Private Function Crowding(ByVal bendIndex As Long) As Double
    If Abs(Abs(BBBend(bendIndex)) - 90#) > 0.0001 Then
        Crowding = BBBend(bendIndex)
    End If
End Function

' No edge ends at the sharp corner of a slanted leg, so
' its length cannot be dimensioned. The lengths measured
' in the model are listed instead.
Private Function LegNote() As String
    Dim leg As Long
    Dim needed As Boolean

    For leg = 1 To BBLegCount
        If Not SquareNeighbours(leg) Then needed = True
        If leg Mod 7 = 1 Then LegNote = LegNote & vbCrLf
        LegNote = LegNote & "L" & leg & " " & _
            Format(BBMeasLeg(leg), "0.000") & "   "
    Next leg
    If Not needed Then LegNote = ""
End Function

' True if the bends at both ends of a leg are square
Private Function SquareNeighbours(ByVal leg As Long) As Boolean
    SquareNeighbours = True
    If leg > 1 Then
        If Abs(Abs(BBBend(leg - 1)) - 90#) > 0.0001 Then _
            SquareNeighbours = False
    End If
    If leg < BBLegCount Then
        If Abs(Abs(BBBend(leg)) - 90#) > 0.0001 Then _
            SquareNeighbours = False
    End If
End Function

' Inside angle of every bend that is not square
Private Function DimensionAngles( _
    ByVal swApp As Object, _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swDraw As SldWorks.DrawingDoc, _
    ByVal swView As SldWorks.View) As String

    Dim vEdges As Variant
    Dim i As Long
    Dim edge1 As Object
    Dim edge2 As Object
    Dim px As Double
    Dim py As Double
    Dim dx1 As Double
    Dim dy1 As Double
    Dim dx2 As Double
    Dim dy2 As Double
    Dim sx As Double
    Dim sy As Double
    Dim bx As Double
    Dim by As Double
    Dim size As Double
    Dim value As Double
    Dim inside As Double
    Dim reach As Double

    vEdges = ViewEdges(swView)

    For i = 1 To BBLegCount - 1
        If Abs(Abs(BBBend(i)) - 90#) > 0.0001 Then
            LegGeometry i, px, py, dx1, dy1
            LegGeometry i + 1, px, py, dx2, dy2
            Set edge1 = SideAEdge(vEdges, i)
            Set edge2 = SideAEdge(vEdges, i + 1)
            If edge1 Is Nothing Or edge2 Is Nothing Then
                DimensionAngles = "edges for bend " & i & " not found"
                Exit Function
            End If

            ' Between the two legs, on the inside of the bend
            bx = dx2 - dx1
            by = dy2 - dy1
            size = Sqr(bx ^ 2 + by ^ 2)
            SheetPoint swApp, swView, px, py, sx, sy
            ' A wide angle has room for its text near the corner
            reach = 0.016
            If Abs(BBBend(i)) < 90# Then reach = 0.01
            value = RawDim(swModel, swDraw, swView, edge1, edge2, _
                sx + bx / size * reach, sy + by / size * reach)
            If value < 0# Then
                DimensionAngles = "angle of bend " & i & " failed"
                Exit Function
            End If

            value = value * 180# / 3.14159265358979
            inside = 180# - Abs(BBBend(i))
            RecordCheck "drawing_angle_" & i, inside, value
        End If
    Next i
End Function

Private Sub SheetPoint( _
    ByVal swApp As Object, _
    ByVal swView As SldWorks.View, _
    ByVal x As Double, _
    ByVal y As Double, _
    ByRef sx As Double, _
    ByRef sy As Double)

    Dim swPoint As Object
    Dim coords(0 To 2) As Double
    Dim vPoint As Variant

    coords(0) = x * IN_M
    coords(1) = y * IN_M
    vPoint = coords
    Set swPoint = swApp.GetMathUtility.CreatePoint((vPoint))
    Set swPoint = swPoint.MultiplyTransform(swView.ModelToViewTransform)
    vPoint = swPoint.ArrayData
    sx = vPoint(0)
    sy = vPoint(1)
End Sub

' Longest edge on the side A line of a leg
Private Function SideAEdge( _
    ByVal vEdges As Variant, _
    ByVal leg As Long) As Object

    Dim i As Long
    Dim a As Variant
    Dim b As Variant
    Dim px As Double
    Dim py As Double
    Dim dx As Double
    Dim dy As Double
    Dim length As Double
    Dim best As Double

    LegGeometry leg, px, py, dx, dy
    px = px * IN_M
    py = py * IN_M

    For i = LBound(vEdges) To UBound(vEdges)
        If EdgeEnds(vEdges(i), a, b) Then
            ' Both ends on the line, edge parallel to the leg
            If Abs((a(0) - px) * dy - (a(1) - py) * dx) < TOL_M And _
                Abs((b(0) - px) * dy - (b(1) - py) * dx) < TOL_M Then
                length = Abs((b(0) - a(0)) * dx + (b(1) - a(1)) * dy)
                If length > best + TOL_M And OnLeg(leg, a, b) Then
                    best = length
                    Set SideAEdge = vEdges(i)
                End If
            End If
        End If
    Next i
End Function

' Another leg can lie on the same line, so the middle
' of the edge must be within this leg.
Private Function OnLeg( _
    ByVal leg As Long, _
    ByVal a As Variant, _
    ByVal b As Variant) As Boolean

    Dim px As Double
    Dim py As Double
    Dim dx As Double
    Dim dy As Double
    Dim along As Double

    LegGeometry leg, px, py, dx, dy
    along = ((a(0) + b(0)) / 2# / IN_M - px) * dx + _
        ((a(1) + b(1)) / 2# / IN_M - py) * dy
    OnLeg = (along > 0# And along < BBLeg(leg))
End Function

' Edge across the thickness at the end of the sheet
Private Function EndEdge( _
    ByVal vEdges As Variant, _
    ByVal leg As Long, _
    ByVal along As Double) As Object

    Dim i As Long
    Dim a As Variant
    Dim b As Variant
    Dim px As Double
    Dim py As Double
    Dim dx As Double
    Dim dy As Double
    Dim t As Double

    LegGeometry leg, px, py, dx, dy

    For i = LBound(vEdges) To UBound(vEdges)
        If EdgeEnds(vEdges(i), a, b) Then
            If Abs((a(0) / IN_M - px) * dx + (a(1) / IN_M - py) * dy _
                - along) < 0.0001 And _
                Abs((b(0) / IN_M - px) * dx + (b(1) / IN_M - py) * dy _
                - along) < 0.0001 Then
                t = Abs((b(0) - a(0)) * dy - (b(1) - a(1)) * dx) / IN_M
                If Abs(t - BBThickness) < 0.0001 Then
                    ' The near corner must be on this leg
                    If Abs(-(a(0) / IN_M - px) * dy + _
                        (a(1) / IN_M - py) * dx) < BBThickness + 0.0001 Then
                        Set EndEdge = vEdges(i)
                        Exit Function
                    End If
                End If
            End If
        End If
    Next i
End Function

' ==========================================
' TOP VIEW: part width, along model Z
' ==========================================
Private Function DimensionWidth( _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swDraw As SldWorks.DrawingDoc, _
    ByVal swView As SldWorks.View) As String

    Dim edge1 As Object
    Dim edge2 As Object
    Dim vOutline As Variant
    Dim value As Double

    If Not ExtremeEdges(ViewEdges(swView), 0#, 0#, 1#, _
        edge1, edge2) Then
        DimensionWidth = "width edges not found"
        Exit Function
    End If

    vOutline = swView.GetOutline
    value = AddDim(swModel, swDraw, swView, edge1, edge2, _
        vOutline(0) - 0.006, (vOutline(1) + vOutline(3)) / 2#)
    If value < 0# Then
        DimensionWidth = "width dimension failed"
        Exit Function
    End If
    RecordCheck "drawing_width", BBWidth, value
End Function

' ==========================================
' FLAT PATTERN: length and width
' ==========================================
Private Function DimensionFlat( _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swDraw As SldWorks.DrawingDoc, _
    ByVal swView As SldWorks.View) As String

    Dim vEdges As Variant
    Dim vOutline As Variant
    Dim edge1 As Object
    Dim edge2 As Object
    Dim ux As Double
    Dim uy As Double
    Dim value As Double
    Dim flatL As Double

    flatL = ExpectedFlatLength()
    vEdges = ViewEdges(swView)
    vOutline = swView.GetOutline

    ' Model Z is the width. The length lies along the leg
    ' that SOLIDWORKS keeps fixed.
    If Not ExtremeEdges(vEdges, 0#, 0#, 1#, edge1, edge2) Then
        DimensionFlat = "flat width edges not found"
        Exit Function
    End If
    value = AddDim(swModel, swDraw, swView, edge1, edge2, _
        vOutline(0) - 0.006, (vOutline(1) + vOutline(3)) / 2#)
    If value < 0# Then
        DimensionFlat = "flat width dimension failed"
        Exit Function
    End If
    RecordCheck "drawing_flat_width", BBWidth, value

    If Not FlatDirection(vEdges, ux, uy) Then
        DimensionFlat = "flat direction not found"
        Exit Function
    End If
    If Not ExtremeEdges(vEdges, ux, uy, 0#, edge1, edge2) Then
        DimensionFlat = "flat length edges not found"
        Exit Function
    End If
    value = AddDim(swModel, swDraw, swView, edge1, edge2, _
        (vOutline(0) + vOutline(2)) / 2#, vOutline(3) + 0.008)
    If value < 0# Then
        DimensionFlat = "flat length dimension failed"
        Exit Function
    End If
    RecordCheck "drawing_flat_length", flatL, value
End Function

' Position of a point along a direction, metre
Private Function Along3( _
    ByVal p As Variant, _
    ByVal ux As Double, _
    ByVal uy As Double, _
    ByVal uz As Double) As Double

    Along3 = p(0) * ux + p(1) * uy + p(2) * uz
End Function

' Direction of the flat sheet: that of the leg across
' which all edges stay within the sheet thickness
Private Function FlatDirection( _
    ByVal vEdges As Variant, _
    ByRef ux As Double, _
    ByRef uy As Double) As Boolean

    Dim leg As Long
    Dim i As Long
    Dim px As Double
    Dim py As Double
    Dim a As Variant
    Dim b As Variant
    Dim s As Double
    Dim lo As Double
    Dim hi As Double

    If Not IsArray(vEdges) Then Exit Function

    For leg = 1 To BBLegCount
        LegGeometry leg, px, py, ux, uy
        lo = 1E+30
        hi = -1E+30
        For i = LBound(vEdges) To UBound(vEdges)
            If EdgeEnds(vEdges(i), a, b) Then
                s = Along3(a, -uy, ux, 0#)
                If s < lo Then lo = s
                If s > hi Then hi = s
                s = Along3(b, -uy, ux, 0#)
                If s < lo Then lo = s
                If s > hi Then hi = s
            End If
        Next i
        If hi >= lo And hi - lo < BBThickness * IN_M + TOL_M Then
            FlatDirection = True
            Exit Function
        End If
    Next leg
End Function

' Straight edges, square to a direction, at its two ends.
' The gap must be larger than the thickness.
Private Function ExtremeEdges( _
    ByVal vEdges As Variant, _
    ByVal ux As Double, _
    ByVal uy As Double, _
    ByVal uz As Double, _
    ByRef edge1 As Object, _
    ByRef edge2 As Object, _
    Optional ByVal shortest As Double = 1.5) As Boolean

    Dim i As Long
    Dim k As Long
    Dim a As Variant
    Dim b As Variant
    Dim s As Double
    Dim length As Double
    Dim lo As Double
    Dim hi As Double
    Dim loLen As Double
    Dim hiLen As Double

    If Not IsArray(vEdges) Then Exit Function
    lo = 1E+30
    hi = -1E+30

    For i = LBound(vEdges) To UBound(vEdges)
        If EdgeEnds(vEdges(i), a, b) Then
            s = Along3(a, ux, uy, uz)
            If Abs(s - Along3(b, ux, uy, uz)) < TOL_M Then
                length = 0#
                For k = 0 To 2
                    length = length + (a(k) - b(k)) ^ 2
                Next k
                length = Sqr(length)

                ' Skip edges across the thickness, unless a wall
                ' is seen on its end
                If length > BBThickness * IN_M * shortest Then
                    If s < lo - TOL_M Or _
                        (Abs(s - lo) < TOL_M And length > loLen) Then
                        lo = s
                        loLen = length
                        Set edge1 = vEdges(i)
                    End If
                    If s > hi + TOL_M Or _
                        (Abs(s - hi) < TOL_M And length > hiLen) Then
                        hi = s
                        hiLen = length
                        Set edge2 = vEdges(i)
                    End If
                End If
            End If
        End If
    Next i

    ExtremeEdges = (hi - lo > BBThickness * IN_M * 1.5)
End Function

' ==========================================
' HOLE NUMBERS ON THE FLAT PATTERN
' Each hole is looked for at its calculated place in
' the flat sheet. A hole that is not there stops the
' drawing, so a number can never sit on a wrong hole.
' ==========================================
Private Function NumberFlatHoles( _
    ByVal swApp As Object, _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swView As SldWorks.View) As String

    Dim h As Long
    Dim x As Double
    Dim y As Double

    For h = 1 To BBHoleCount
        If FlatPoint(swApp, swView, FlatAlong(h), _
            BBHoleAcross(h), x, y) = False Then
            NumberFlatHoles = _
                "a hole is not at its place in the flat view"
            Exit Function
        End If
        AddNote swModel, CStr(h), x - 0.0065, y + 0.0075
    Next h
End Function

' The flat view must show the etched face: across then runs
' down the sheet, or up if the part was turned over
Private Function CheckFlatFace( _
    ByVal swApp As Object, _
    ByVal swView As SldWorks.View) As String

    Dim x1 As Double
    Dim y1 As Double
    Dim x2 As Double
    Dim y2 As Double

    If FlatPoint(swApp, swView, 0#, 0#, x1, y1) = False Or _
        FlatPoint(swApp, swView, 0#, BBWidth, x2, y2) = False Then
        CheckFlatFace = "flat view does not match the part"
    ElseIf (y2 > y1) <> FlatIsFlipped() Then
        CheckFlatFace = "flat view shows the wrong face"
    End If
End Function

' Turn the flat view level, with leg 1 on the left
Private Sub LevelFlatView( _
    ByVal swApp As Object, _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swView As SldWorks.View)

    Dim x1 As Double
    Dim y1 As Double
    Dim x2 As Double
    Dim y2 As Double
    Dim turn As Double

    If FlatPoint(swApp, swView, 0#, 0#, x1, y1) = False Then Exit Sub
    If FlatPoint(swApp, swView, ExpectedFlatLength(), 0#, x2, y2) _
        = False Then Exit Sub

    If Abs(x2 - x1) < 0.000001 Then
        turn = 1.5707963267949 * Sgn(y2 - y1)
    Else
        turn = Atn((y2 - y1) / (x2 - x1))
        If x2 < x1 Then turn = turn + 3.14159265358979
    End If

    If Abs(turn) > 0.0001 Then
        swView.Angle = swView.Angle - turn
        swModel.ForceRebuild3 False
    End If
End Sub

' Sheet position of a point in the flat sheet, measured
' from the start of leg 1. False if any hole is not where
' the calculation puts it.
Private Function FlatPoint( _
    ByVal swApp As Object, _
    ByVal swView As SldWorks.View, _
    ByVal along As Double, _
    ByVal across As Double, _
    ByRef x As Double, _
    ByRef y As Double) As Boolean

    Dim vEdges As Variant
    Dim edge1 As Object
    Dim edge2 As Object
    Dim edgeZ1 As Object
    Dim edgeZ2 As Object
    Dim a As Variant
    Dim b As Variant
    Dim ux As Double
    Dim uy As Double
    Dim attempt As Long
    Dim h As Long
    Dim start As Double
    Dim sign As Double
    Dim z0 As Double
    Dim found As Boolean
    Dim coords(0 To 2) As Double
    Dim vPoint As Variant
    Dim swPoint As Object

    vEdges = ViewEdges(swView)
    If Not FlatDirection(vEdges, ux, uy) Then Exit Function
    If Not ExtremeEdges(vEdges, ux, uy, 0#, edge1, edge2) _
        Then Exit Function
    If Not ExtremeEdges(vEdges, 0#, 0#, 1#, edgeZ1, edgeZ2) _
        Then Exit Function
    EdgeEnds edgeZ1, a, b
    z0 = a(2)

    ' Leg 1 starts at one end or at the other
    For attempt = 1 To 2
        sign = 1#
        EdgeEnds edge1, a, b
        If attempt = 2 Then
            sign = -1#
            EdgeEnds edge2, a, b
        End If
        start = Along3(a, ux, uy, 0#)

        found = True
        For h = 1 To BBHoleCount
            If Not RoundEdgeAt(vEdges, ux, uy, _
                start + sign * FlatAlong(h) * IN_M, _
                z0 + BBHoleAcross(h) * IN_M, h) Then found = False
        Next h
        If found Then Exit For
    Next attempt
    If Not found Then Exit Function

    ' a lies at the start of the sheet, move along from there
    coords(0) = a(0) + sign * along * IN_M * ux
    coords(1) = a(1) + sign * along * IN_M * uy
    coords(2) = z0 + across * IN_M
    vPoint = coords
    Set swPoint = swApp.GetMathUtility.CreatePoint((vPoint))
    Set swPoint = swPoint.MultiplyTransform(swView.ModelToViewTransform)
    vPoint = swPoint.ArrayData
    x = vPoint(0)
    y = vPoint(1)
    FlatPoint = True
End Function

' Round edge of hole h: its own centre, or one slot end
Private Function RoundEdgeAt( _
    ByVal vEdges As Variant, _
    ByVal ux As Double, _
    ByVal uy As Double, _
    ByVal place As Double, _
    ByVal z As Double, _
    ByVal h As Long) As Boolean

    Dim i As Long
    Dim swEdge As SldWorks.Edge
    Dim swCurve As SldWorks.Curve
    Dim vCircle As Variant
    Dim reach As Double
    Dim radius As Double

    radius = BBMeasSize(h) / 2# * IN_M
    If BBSlotLength(h) > 0# Then
        reach = BBSlotLength(h) / 2# * IN_M - radius
        If BBSlotAcross(h) Then
            z = z + reach
        Else
            place = place + reach
        End If
    End If

    For i = LBound(vEdges) To UBound(vEdges)
        Set swEdge = vEdges(i)
        Set swCurve = swEdge.GetCurve
        If swCurve.IsCircle Then
            vCircle = swCurve.CircleParams
            If Abs(Along3(vCircle, ux, uy, 0#) - place) < TOL_M And _
                Abs(vCircle(2) - z) < TOL_M And _
                Abs(vCircle(6) - radius) < TOL_M Then
                RoundEdgeAt = True
                Exit Function
            End If
        End If
    Next i
End Function

' Sheet sketches use the sheet scale, so the lines are
' drawn larger by the same ratio.
Private Sub DrawBox( _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal ratio As Long, _
    ByVal x1 As Double, _
    ByVal y1 As Double, _
    ByVal x2 As Double, _
    ByVal y2 As Double)

    Dim swDraw As SldWorks.DrawingDoc

    Set swDraw = swModel
    swDraw.ActivateSheet swDraw.GetCurrentSheet.GetName
    swModel.ClearSelection2 True
    swModel.SetAddToDB True
    SheetLine swModel, x1 * ratio, y1 * ratio, x2 * ratio, y1 * ratio
    SheetLine swModel, x2 * ratio, y1 * ratio, x2 * ratio, y2 * ratio
    SheetLine swModel, x2 * ratio, y2 * ratio, x1 * ratio, y2 * ratio
    SheetLine swModel, x1 * ratio, y2 * ratio, x1 * ratio, y1 * ratio
    swModel.SetAddToDB False
    swModel.ClearSelection2 True
End Sub

' Magenta marks on the UP bend lines of the flat view, at the
' same places as in the DXF
Private Function DrawEtchMarks( _
    ByVal swApp As Object, _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swView As SldWorks.View, _
    ByVal ratio As Long) As String

    Dim swDraw As SldWorks.DrawingDoc
    Dim i As Long
    Dim mark As Long
    Dim n As Long
    Dim total As Long
    Dim x1(1 To 40) As Double
    Dim y1(1 To 40) As Double
    Dim x2(1 To 40) As Double
    Dim y2(1 To 40) As Double

    For i = 1 To BBLegCount - 1
        For mark = 1 To IIf(BendIsUp(i), EtchMarkCount(), 0)
            total = total + 1
            If FlatPoint(swApp, swView, BendLineAlong(i), _
                EtchStart(mark), x1(total), y1(total)) = False Or _
                FlatPoint(swApp, swView, BendLineAlong(i), _
                EtchStart(mark) + ETCH_LENGTH, _
                x2(total), y2(total)) = False Then
                DrawEtchMarks = "etch mark on bend " & i & " not placed"
                Exit Function
            End If
        Next mark
    Next i

    Set swDraw = swModel
    swDraw.ActivateSheet swDraw.GetCurrentSheet.GetName
    swModel.ClearSelection2 True
    swModel.SetAddToDB True
    For n = 1 To total
        SheetLine swModel, x1(n) * ratio, y1(n) * ratio, _
            x2(n) * ratio, y2(n) * ratio, RGB(255, 0, 255), swLW_THICK4
    Next n
    swModel.SetAddToDB False
    swModel.ClearSelection2 True
End Function

Private Sub SheetLine( _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal x1 As Double, _
    ByVal y1 As Double, _
    ByVal x2 As Double, _
    ByVal y2 As Double, _
    Optional ByVal lineColor As Long = 0, _
    Optional ByVal weight As Long = -1)

    Dim swSeg As SldWorks.SketchSegment

    Set swSeg = swModel.SketchManager.CreateLine( _
        x1, y1, 0#, x2, y2, 0#)
    If swSeg Is Nothing Then Exit Sub
    swSeg.Color = lineColor
    If weight >= 0 Then swSeg.Width = weight
End Sub

' ==========================================
' HOLE TABLE, filled with values measured in CAD
' ==========================================
Private Function HoleTable(ByVal swDraw As SldWorks.DrawingDoc) As String
    Dim swTable As SldWorks.TableAnnotation
    Dim titles As Variant
    Dim widths As Variant
    Dim h As Long
    Dim c As Long

    If BBHoleCount = 0 Then Exit Function

    Set swTable = swDraw.InsertTableAnnotation2( _
        False, 0.24, 0.264, 1, "", BBHoleCount + 1, 6)
    If swTable Is Nothing Then
        HoleTable = "hole table was not created"
        Exit Function
    End If

    widths = Array(0.01, 0.034, 0.066, 0.014, 0.022, 0.022)
    For c = 0 To 5
        swTable.SetColumnWidth c, widths(c), 0
    Next c

    titles = Array("NO", "SCREW", "SIZE", "LEG", "ALONG", "ACROSS")
    For c = 0 To 5
        swTable.Text(0, c) = titles(c)
    Next c

    For h = 1 To BBHoleCount
        swTable.Text(h, 0) = CStr(h)
        swTable.Text(h, 1) = BBHoleScrew(h) & " " & UCase$(BBHoleFit(h))
        swTable.Text(h, 2) = HoleSizeText(h)
        swTable.Text(h, 3) = BBHoleLeg(h) & BBHoleFace(h)
        swTable.Text(h, 4) = Format(BBMeasAlong(h), "0.000")
        swTable.Text(h, 5) = Format(BBMeasAcross(h), "0.000")
    Next h
End Function

' ==========================================
' INFORMATION BOX: part data, and springback for every
' different bend angle
' ==========================================
Private Function ToleranceNote() As String
    ToleranceNote = "TOLERANCES: NOT SPECIFIED."
    If BBTolLinear > 0# And BBTolAngle > 0# Then
        ToleranceNote = "TOL +/-" & _
            Format(BBTolLinear, "0.000") & ", +/-" & _
            Format(BBTolAngle, "0.0") & " DEG."
    End If
    ToleranceNote = ToleranceNote & _
        " ENGINEER APPROVAL REQUIRED BEFORE FABRICATION"
End Function

' Blank cells are filled in by hand
Private Function TitleBlock( _
    ByVal swDraw As SldWorks.DrawingDoc, _
    ByVal partId As String) As String

    Dim swTable As SldWorks.TableAnnotation
    Dim titles As Variant
    Dim widths As Variant
    Dim c As Long

    Set swTable = swDraw.InsertTableAnnotation2( _
        False, 0.01, 0.0202, 1, "", 2, 6)
    If swTable Is Nothing Then
        TitleBlock = "title block was not created"
        Exit Function
    End If
    widths = Array(0.05, 0.016, 0.034, 0.03, 0.055, 0.035)
    titles = Array("PART", "REV", "DATE", "DRAWN BY", _
        "APPROVED BY", "APPR. DATE")
    For c = 0 To 5
        swTable.SetColumnWidth c, widths(c), 0
        swTable.Text(0, c) = titles(c)
    Next c
    swTable.Text(1, 0) = partId
    swTable.Text(1, 1) = "-"
    swTable.Text(1, 2) = Format(Now, "yyyy-mm-dd")
    swTable.Text(1, 3) = "MACRO"
End Function

Private Function InfoRows() As Long
    InfoRows = UBound(DifferentAngles()) + 2
End Function

Private Function DifferentAngles() As Variant
    Dim list() As Double
    Dim n As Long
    Dim i As Long
    Dim k As Long
    Dim known As Boolean

    ReDim list(0 To 0)
    For i = 1 To BBLegCount - 1
        known = False
        For k = 0 To n - 1
            If Abs(list(k) - Abs(BBBend(i))) < 0.0001 Then known = True
        Next k
        If Not known And n < 4 Then
            ReDim Preserve list(0 To n)
            list(n) = Abs(BBBend(i))
            n = n + 1
        End If
    Next i
    DifferentAngles = list
End Function

Private Function InfoTable(ByVal swDraw As SldWorks.DrawingDoc) As String
    Dim swTable As SldWorks.TableAnnotation
    Dim angles As Variant
    Dim titles As Variant
    Dim widths As Variant
    Dim c As Long
    Dim k As Long
    Dim i As Long

    angles = DifferentAngles()
    Set swTable = swDraw.InsertTableAnnotation2( _
        False, 0.23, INFO_TOP, 1, "", InfoRows(), 9)
    If swTable Is Nothing Then
        InfoTable = "information box was not created"
        Exit Function
    End If

    widths = Array(0.023, 0.02, 0.017, 0.021, 0.025, 0.023, _
        0.015, 0.0283, 0.0195)
    titles = Array("MATERIAL", "WEIGHT", "THICK", "INSIDE R", _
        "OUTSIDE R", "K-FACTOR", "BEND", "SPRINGBACK", "BEND TO")
    For c = 0 To 8
        swTable.SetColumnWidth c, widths(c), 0
        swTable.Text(0, c) = titles(c)
    Next c

    swTable.Text(1, 0) = "-"
    swTable.Text(1, 1) = "-"
    If MaterialKnown() Then
        swTable.Text(1, 0) = BBMaterial
        swTable.Text(1, 1) = Format(PartWeight(), "0.00") & " LB"
    End If
    swTable.Text(1, 2) = Format(BBThickness, "0.0000")
    swTable.Text(1, 3) = Format(BBRadius, "0.0000")
    swTable.Text(1, 4) = Format(BBRadius + BBThickness, "0.0000")
    swTable.Text(1, 5) = Format(BBKFactor, "0.000")

    For k = 0 To UBound(angles)
        swTable.Text(k + 1, 6) = CStr(angles(k))
        swTable.Text(k + 1, 7) = "-"
        swTable.Text(k + 1, 8) = "-"
        For i = BBLegCount - 1 To 1 Step -1
            If MaterialKnown() And _
                Abs(angles(k) - Abs(BBBend(i))) < 0.0001 Then
                swTable.Text(k + 1, 7) = _
                    Format(SpringbackLow(i), "0.0") & "-" & _
                    Format(SpringbackHigh(i), "0.0")
                swTable.Text(k + 1, 8) = Format(BendTarget(i), "0.0")
            End If
        Next i
    Next k
End Function

Private Function BendNote() As String
    Dim i As Long

    BendNote = "ALL BENDS 90 DEG."
    For i = 1 To BBLegCount - 1
        If Abs(Abs(BBBend(i)) - 90#) > 0.0001 Then
            BendNote = "BEND ANGLES AS SHOWN."
        End If
    Next i
End Function

Private Function PartNotes( _
    ByVal partId As String, _
    ByVal ratio As Long) As String

    PartNotes = partId & "   SCALE 1:" & ratio & "   INCHES, DEGREES"
    If BendWarnings() <> "" Then
        PartNotes = PartNotes & "   BENDING WARNINGS: SEE REPORT"
    End If
    PartNotes = PartNotes & vbCrLf & _
        "SPRINGBACK IS AN ESTIMATE. TRY THE ANGLE ON SCRAP FIRST." & _
        vbCrLf
    If TrayActive Then
        PartNotes = PartNotes & TrayNote()
    Else
        PartNotes = PartNotes & BendNote() & _
            " LEGS: SIDE A, TO SHARP CORNERS." & LegNote()
    End If
    PartNotes = PartNotes & vbCrLf & _
        "ETCH UP BENDS (MAGENTA): " & Format(ETCH_LENGTH, "0.000") & _
        " LONG, " & Format(ETCH_MARGIN, "0.000") & _
        " FROM EDGE. DO NOT CUT." & vbCrLf & _
        ToleranceNote()
End Function

Private Sub AddNote( _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal text As String, _
    ByVal x As Double, _
    ByVal y As Double)

    Dim swDraw As SldWorks.DrawingDoc
    Dim swNote As SldWorks.Note
    Dim swAnn As SldWorks.Annotation

    ' Without an active view the note belongs to the sheet
    Set swDraw = swModel
    swDraw.ActivateSheet swDraw.GetCurrentSheet.GetName
    swModel.ClearSelection2 True

    Set swNote = swModel.InsertNote(text)
    If swNote Is Nothing Then Exit Sub
    Set swAnn = swNote.GetAnnotation
    swAnn.SetPosition2 x, y, 0#
    swModel.ClearSelection2 True
End Sub

Private Function SaveDrawing( _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal path As String) As String

    Dim errors As Long
    Dim warnings As Long
    Dim result As Boolean
    Dim choice As Object

    If Dir$(path) <> "" Then
        SaveDrawing = "file exists: " & path
        Exit Function
    End If

    ' All sheets are chosen here. Otherwise SOLIDWORKS can open
    ' a window that asks for them, and the run waits for a click
    If LCase$(Right$(path, 4)) = ".pdf" Then
        Set choice = Application.SldWorks.GetExportFileData(1)
        choice.SetSheets 1, Empty
        choice.ViewPdfAfterSaving = False
    End If
    result = swModel.Extension.SaveAs( _
        path, 0, 1, choice, errors, warnings)
    If result = False Or errors <> 0 Or Dir$(path) = "" Then
        SaveDrawing = "not saved (" & errors & "): " & path
    End If
End Function

' ==========================================
' TRAY DRAWING, returns "" or what went wrong
' ==========================================
Private Function TrayNote() As String
    Dim side As Long

    TrayNote = "OUTSIDE HEIGHT:"
    For side = 1 To 4
        If TrayFlange(side) > 0# Then
            TrayNote = TrayNote & "  " & _
                Choose(side, "FRONT ", "RIGHT ", "BACK ", "LEFT ") & _
                Format(TrayMeasFlange(side), "0.000")
        End If
    Next side
    TrayNote = TrayNote & vbCrLf & "CORNERS: OBROUND RELIEF " & _
        Format(TrayRelief, "0.000") & ", WELD GAP " & _
        Format(TrayMeasGap, "0.000")
End Function

Private Function TrayRatio() As Long
    Dim minX As Double
    Dim minY As Double
    Dim sizeX As Double
    Dim sizeY As Double

    TrayFlatSize minX, minY, sizeX, sizeY
    TrayRatio = 1
    Do While sizeX * IN_M / TrayRatio > 0.15 Or _
        sizeY * IN_M / TrayRatio > 0.06
        TrayRatio = TrayRatio + 1
        If TrayRatio > 100 Then Exit Do
    Loop
End Function

Public Function BuildTrayDrawing( _
    ByVal swApp As Object, _
    ByVal partId As String, _
    ByVal basePath As String) As String

    On Error GoTo Failed

    Dim swModel As SldWorks.ModelDoc2
    Dim swDraw As SldWorks.DrawingDoc
    Dim swPlan As SldWorks.View
    Dim swSide As SldWorks.View
    Dim swIso As SldWorks.View
    Dim swFlat As SldWorks.View
    Dim template As String
    Dim partPath As String
    Dim ratio As Long
    Dim oldInput As Boolean
    Dim inputChanged As Boolean
    Dim vOutline As Variant
    Dim problem As String
    Dim h As Long
    Dim x As Double
    Dim y As Double
    Dim minX As Double
    Dim minY As Double
    Dim sizeX As Double
    Dim sizeY As Double
    Dim highest As Double

    mStep = "open template"
    partPath = basePath & ".SLDPRT"
    template = swApp.GetUserPreferenceStringValue(swDefaultTemplateDrawing)
    Set swModel = swApp.NewDocument(template, 12, SHEET_W, SHEET_H)
    If swModel Is Nothing Then
        BuildTrayDrawing = "drawing was not created"
        Exit Function
    End If
    Set swDraw = swModel
    ratio = TrayRatio()
    swDraw.SetupSheet5 swDraw.GetCurrentSheet.GetName, 12, 13, _
        1, ratio, False, "", SHEET_W, SHEET_H, "", True

    oldInput = swApp.GetUserPreferenceToggle(swInputDimValOnCreate)
    swApp.SetUserPreferenceToggle swInputDimValOnCreate, False
    inputChanged = True

    mStep = "views"
    Set swPlan = swDraw.CreateDrawViewFromModelView3( _
        partPath, "*Front", 0.11, 0.2, 0)
    Set swSide = swDraw.CreateDrawViewFromModelView3( _
        partPath, "*Bottom", 0.11, 0.09, 0)
    Set swIso = swDraw.CreateDrawViewFromModelView3( _
        partPath, "*Isometric", 0.32, 0.195, 0)
    Set swFlat = swDraw.CreateFlatPatternViewFromModelView3( _
        partPath, "", 0.32, 0.11, 0, False, True)
    If swPlan Is Nothing Or swSide Is Nothing Or _
        swIso Is Nothing Or swFlat Is Nothing Then
        problem = "a view was not created"
        GoTo Finish
    End If
    swPlan.ScaleRatio = RatioArray(ratio)
    swSide.ScaleRatio = RatioArray(ratio)
    swIso.ScaleRatio = RatioArray(ratio * 2)
    swFlat.ScaleRatio = RatioArray(ratio)
    swModel.ForceRebuild3 False

    mStep = "turn flat view"
    problem = LevelTrayFlat(swApp, swModel, swFlat)
    If problem <> "" Then GoTo Finish

    mStep = "plan dimensions"
    problem = DimensionSpan(swModel, swDraw, swPlan, 1#, 0#, 0#, _
        "drawing_length", TrayLength, True)
    If problem = "" Then problem = DimensionSpan(swModel, swDraw, _
        swPlan, 0#, 1#, 0#, "drawing_width", TrayWidth, False)
    If problem <> "" Then GoTo Finish

    mStep = "height dimension"
    For h = 1 To 4
        If TrayFlange(h) > highest Then highest = TrayFlange(h)
    Next h
    problem = DimensionSpan(swModel, swDraw, swSide, 0#, 0#, 1#, _
        "drawing_height", highest, False)
    If problem <> "" Then GoTo Finish

    mStep = "flat dimensions"
    TrayFlatSize minX, minY, sizeX, sizeY
    problem = DimensionSpan(swModel, swDraw, swFlat, 1#, 0#, 0#, _
        "drawing_flat_length", sizeX, True)
    If problem = "" Then problem = DimensionSpan(swModel, swDraw, _
        swFlat, 0#, 1#, 0#, "drawing_flat_width", sizeY, False)
    If problem <> "" Then GoTo Finish

    mStep = "hole numbers"
    For h = 1 To TrayHoleCount
        SheetPoint swApp, swFlat, TrayHoleX(h), TrayHoleY(h), x, y
        AddNote swModel, CStr(h), x - 0.0065, y + 0.0075
    Next h

    mStep = "etch marks"
    DrawTrayMarks swApp, swModel, swFlat, ratio

    mStep = "table"
    problem = TrayHoleTable(swDraw)
    If problem <> "" Then GoTo Finish

    mStep = "notes"
    vOutline = swPlan.GetOutline
    AddNote swModel, "TOP VIEW", vOutline(0), vOutline(1) - 0.004
    vOutline = swSide.GetOutline
    AddNote swModel, "FRONT VIEW", vOutline(0), vOutline(1) - 0.004
    vOutline = swFlat.GetOutline
    AddNote swModel, "FLAT PATTERN", vOutline(0), vOutline(1) - 0.006
    AddNote swModel, PartNotes(partId, ratio), 0.235, _
        INFO_TOP - 0.0051 * InfoRows() - 0.003

    mStep = "information box"
    problem = InfoTable(swDraw)
    If problem <> "" Then GoTo Finish

    mStep = "title block"
    problem = TitleBlock(swDraw, partId)
    If problem <> "" Then GoTo Finish

    mStep = "border"
    DrawBox swModel, ratio, 0.01, 0.01, SHEET_W - 0.01, SHEET_H - 0.01
    DrawBox swModel, ratio, 0.23, 0.01, SHEET_W - 0.01, INFO_TOP

    mStep = "save"
    swModel.ClearSelection2 True
    swModel.ForceRebuild3 False
    swModel.ViewZoomtofit2
    problem = SaveDrawing(swModel, basePath & ".SLDDRW")
    If problem = "" Then problem = SaveDrawing(swModel, basePath & ".pdf")

Finish:
    If inputChanged Then
        swApp.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
    End If
    BuildTrayDrawing = problem
    Exit Function

Failed:
    problem = "drawing step " & mStep & ": " & Err.Description
    Resume Finish
End Function

' Front side at the bottom, left side on the left, seen
' from the open side
Private Function LevelTrayFlat( _
    ByVal swApp As Object, _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swView As SldWorks.View) As String

    Dim x0 As Double
    Dim y0 As Double
    Dim x1 As Double
    Dim y1 As Double
    Dim turn As Double

    SheetPoint swApp, swView, 0#, 0#, x0, y0
    SheetPoint swApp, swView, TrayLength, 0#, x1, y1
    If Abs(x1 - x0) < 0.000001 Then
        turn = 1.5707963267949 * Sgn(y1 - y0)
    Else
        turn = Atn((y1 - y0) / (x1 - x0))
        If x1 < x0 Then turn = turn + 3.14159265358979
    End If
    If Abs(turn) > 0.0001 Then
        swView.Angle = swView.Angle - turn
        swModel.ForceRebuild3 False
    End If

    SheetPoint swApp, swView, 0#, 0#, x0, y0
    SheetPoint swApp, swView, 0#, TrayWidth, x1, y1
    If y1 <= y0 Then LevelTrayFlat = "flat view shows the wrong face"
End Function

Private Function DimensionSpan( _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swDraw As SldWorks.DrawingDoc, _
    ByVal swView As SldWorks.View, _
    ByVal ux As Double, _
    ByVal uy As Double, _
    ByVal uz As Double, _
    ByVal name As String, _
    ByVal expected As Double, _
    ByVal above As Boolean) As String

    Dim edge1 As Object
    Dim edge2 As Object
    Dim vOutline As Variant
    Dim value As Double

    If Not ExtremeEdges(ViewEdges(swView), ux, uy, uz, _
        edge1, edge2, IIf(uz > 0#, 0.5, 1.5)) Then
        DimensionSpan = name & ": edges not found"
        Exit Function
    End If
    vOutline = swView.GetOutline
    If above Then
        value = AddDim(swModel, swDraw, swView, edge1, edge2, _
            (vOutline(0) + vOutline(2)) / 2#, vOutline(3) + 0.006)
    Else
        value = AddDim(swModel, swDraw, swView, edge1, edge2, _
            vOutline(0) - 0.006, (vOutline(1) + vOutline(3)) / 2#)
    End If
    If value < 0# Then
        DimensionSpan = name & ": dimension failed"
        Exit Function
    End If
    RecordCheck name, expected, value
End Function

Private Sub DrawTrayMarks( _
    ByVal swApp As Object, _
    ByVal swModel As SldWorks.ModelDoc2, _
    ByVal swView As SldWorks.View, _
    ByVal ratio As Long)

    Dim swDraw As SldWorks.DrawingDoc
    Dim side As Long
    Dim mark As Long
    Dim n As Long
    Dim total As Long
    Dim size As Double
    Dim s As Double
    Dim x1 As Double
    Dim y1 As Double
    Dim x2 As Double
    Dim y2 As Double
    Dim ax(1 To 8) As Double
    Dim ay(1 To 8) As Double
    Dim bx(1 To 8) As Double
    Dim by(1 To 8) As Double

    For side = 1 To 4
        If TrayFlange(side) > 0# Then
            TrayBendLine side, x1, y1, x2, y2
            size = TrayBendLength(side)
            For mark = 1 To EtchMarkCount(size)
                total = total + 1
                s = EtchStart(mark, size) / size
                SheetPoint swApp, swView, x1 + s * (x2 - x1), _
                    y1 + s * (y2 - y1), ax(total), ay(total)
                s = (EtchStart(mark, size) + ETCH_LENGTH) / size
                SheetPoint swApp, swView, x1 + s * (x2 - x1), _
                    y1 + s * (y2 - y1), bx(total), by(total)
            Next mark
        End If
    Next side

    Set swDraw = swModel
    swDraw.ActivateSheet swDraw.GetCurrentSheet.GetName
    swModel.ClearSelection2 True
    swModel.SetAddToDB True
    For n = 1 To total
        SheetLine swModel, ax(n) * ratio, ay(n) * ratio, _
            bx(n) * ratio, by(n) * ratio, RGB(255, 0, 255), swLW_THICK4
    Next n
    swModel.SetAddToDB False
    swModel.ClearSelection2 True
End Sub

Private Function TrayHoleTable( _
    ByVal swDraw As SldWorks.DrawingDoc) As String

    Dim swTable As SldWorks.TableAnnotation
    Dim titles As Variant
    Dim widths As Variant
    Dim h As Long
    Dim c As Long
    Dim d As Double
    Dim dMax As Double
    Dim sink As Double

    If TrayHoleCount = 0 Then Exit Function
    Set swTable = swDraw.InsertTableAnnotation2( _
        False, 0.24, 0.264, 1, "", TrayHoleCount + 1, 5)
    If swTable Is Nothing Then
        TrayHoleTable = "hole table was not created"
        Exit Function
    End If
    widths = Array(0.01, 0.036, 0.066, 0.028, 0.028)
    titles = Array("NO", "SCREW", "SIZE", "FROM LEFT", "FROM FRONT")
    For c = 0 To 4
        swTable.SetColumnWidth c, widths(c), 0
        swTable.Text(0, c) = titles(c)
    Next c
    For h = 1 To TrayHoleCount
        LookupScrew TrayHoleScrew(h), TrayHoleFit(h), d, dMax, sink
        swTable.Text(h, 0) = CStr(h)
        swTable.Text(h, 1) = TrayHoleScrew(h) & " " & _
            UCase$(TrayHoleFit(h))
        swTable.Text(h, 2) = Format(d, "0.000")
        If TraySlotLength(h) > 0# Then
            swTable.Text(h, 2) = Format(d, "0.000") & " x " & _
                Format(TraySlotLength(h), "0.000") & " SLOT"
        End If
        swTable.Text(h, 3) = Format(TrayHoleX(h), "0.000")
        swTable.Text(h, 4) = Format(TrayHoleY(h), "0.000")
    Next h
End Function
