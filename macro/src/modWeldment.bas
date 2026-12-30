Attribute VB_Name = "modWeldment"
Option Explicit

' ==========================================
' WELDED ASSEMBLY OF FLAT AND BENT PLATES, V0.5
' form -> multibody part -> measured bodies ->
' cut list, parts list, information boxes,
' etched weld lines, drawing and laser files
'
' Every body is measured after the build. Weld
' lines come from the measured bodies, not from
' the form. tools\verify_weldment.py calculates
' everything again from the form and compares.
'
' A bent piece is made of legs. Its flat pattern is
' measured in a configuration of its own, because
' SOLIDWORKS unfolds one body at a time. It is then
' treated like any flat plate: mLo, mHi and mAx hold the
' flat piece, the leg arrays hold the folded one.
'
' y is up and z points to the viewer, as in a
' new SOLIDWORKS part.
' ==========================================

Private Const M As Double = 0.0254
Private Const TOL As Double = 0.0001
Private Const SHEET_W As Double = 17#
Private Const SHEET_H As Double = 11#
Private Const ETCH_COLOR As Long = 16711935
Private Const BEND_MARK As Double = 0.375
Private Const PI As Double = 3.14159265358979
Private Const FLAT_CFG As String = "FLAT"

Private mApp As Object
Private mPart As Object
Private mDraw As Object
Private mStep As String
Private mOutcome As String
Private mLog As Integer
Private mFault As Long

Private mPartId As String
Private mMaterial As String
Private mQty As Long
Private mMargin As Double
Private mAskLines As Boolean
Private mAskName As Boolean
Private mAskMarks As Boolean

Private mN As Long
Private mLo(1 To 60, 0 To 2) As Double
Private mHi(1 To 60, 0 To 2) As Double
Private mAx(1 To 60) As Long
Private mDesc(1 To 60) As String
Private mMethod(1 To 60) As String
Private mBody(1 To 60) As Object
Private mBodyName(1 To 60) As String
Private mItem(1 To 60) As Long
Private mCount(1 To 60) As Long
Private mName(1 To 60) As String
Private mSuffix(1 To 60) As String
Private mSide(1 To 60) As Long
Private mShown(1 To 60) As Boolean
Private mMove(1 To 60) As Double
Private mExploded As Boolean

' Bent pieces
Private mAnyBent As Boolean
Private mAskBend As Boolean
Private mCfg As String
Private mK As Double
Private mBent(1 To 60) As Boolean
Private mFeat(1 To 60) As String
Private mRun(1 To 60) As Long
Private mT(1 To 60) As Double
Private mR(1 To 60) As Double
Private mDevLen(1 To 60) As Double
Private mVol(1 To 60) As Double
Private mFlatName(1 To 60) As String
Private mScale(1 To 60) As Long
' Cut corners of a flat plate: 0 low low, 1 high low,
' 2 high high, 3 low high, in its two directions
Private mClip(1 To 60, 0 To 3) As Double
Private mFlatCfg(1 To 60) As String
Private mFixed(1 To 60) As Long
Private mCorner(1 To 60, 0 To 8, 0 To 2) As Double
Private mFoLo(1 To 60, 0 To 2) As Double
Private mFoHi(1 To 60, 0 To 2) As Double

' Legs. A flat plate is one leg. mLT points from face A,
' the face with the path of the form, into the material
Private mLegs As Long
Private mFirst(1 To 60) As Long
Private mLast(1 To 60) As Long
Private mLP(1 To 300) As Long
Private mLLo(1 To 300, 0 To 2) As Double
Private mLHi(1 To 300, 0 To 2) As Double
Private mLAx(1 To 300) As Long
Private mLT(1 To 300) As Long
Private mLAlong(1 To 300) As Long
Private mLSign(1 To 300) As Long
Private mLDev(1 To 300) As Double
Private mLSoft(1 To 300, 0 To 1) As Double

Private mBends As Long
Private mBP(1 To 240) As Long
Private mBLeg(1 To 240) As Long
Private mBC(1 To 240, 0 To 2) As Double
Private mBOut(1 To 240) As Boolean
Private mBDev(1 To 240) As Double

Private mHoles As Long
Private mHPlate(1 To 200) As Long
Private mHAt(1 To 200, 0 To 2) As Double
Private mHLeg(1 To 200) As Long
Private mHFlat(1 To 200, 0 To 2) As Double
Private mHDia(1 To 200) As Double

' Etched lines and marks, in the two directions of the plate
Private mLines As Long
Private mEPlate(1 To 900) As Long
Private mEAt(1 To 900, 0 To 3) As Double
Private mMarks As Long
Private mTPlate(1 To 300) As Long
Private mTText(1 To 300) As String
Private mTAt(1 To 300, 0 To 1) As Double

' ==========================================
' START. Returns "" or what went wrong
' ==========================================
Public Function RunWeldment( _
    ByVal swApp As Object, _
    ByVal json As String, _
    ByVal basePath As String) As String

    On Error GoTo Failed
    Dim problem As String
    Dim ok As Boolean
    Dim i As Long

    Set mApp = swApp
    Set mPart = Nothing
    Set mDraw = Nothing
    mLines = 0
    mMarks = 0
    mLegs = 0
    mBends = 0
    mAnyBent = False
    mK = 0.44
    mCfg = ""
    mOutcome = "REJECTED"
    For i = 1 To 60
        Set mBody(i) = Nothing
        mBodyName(i) = ""
        mFlatName(i) = ""
        mFlatCfg(i) = ""
        mBent(i) = False
        mItem(i) = 0
    Next i
    mLog = FreeFile
    Open basePath & "_weldment.csv" For Output As #mLog

    mStep = "read the form"
    problem = ReadForm(json)
    If problem <> "" Then
        mOutcome = "BLOCKED"
        GoTo Finish
    End If
    mStep = "check the form"
    problem = CheckTouch()
    If problem <> "" Then GoTo Finish
    mOutcome = "FAIL"
    mStep = "build"
    problem = BuildPlates()
    If problem <> "" Then GoTo Finish
    mStep = "measure"
    problem = MeasurePlates()
    If problem <> "" Then GoTo Finish
    mStep = "flat patterns"
    problem = Unfold()
    If problem <> "" Then GoTo Finish
    mStep = "etched lines"
    FindEtch
    mStep = "cut list"
    problem = NameItems()
    If problem <> "" Then GoTo Finish
    mStep = "exploded view"
    problem = Explode()
    If problem <> "" Then GoTo Finish
    mStep = "read the cut list back"
    If mFault > 0 Then InjectFault
    problem = CheckItems()
    If problem <> "" Then GoTo Finish
    mStep = "save part"
    problem = SaveAsNew(mPart, basePath & ".SLDPRT")
    If problem <> "" Then GoTo Finish
    problem = SaveAsNew(mPart, basePath & ".step")
    If problem <> "" Then GoTo Finish
    mStep = "drawing"
    problem = BuildDrawing(basePath)
    If problem <> "" Then GoTo Finish
    mStep = "laser files"
    FindBodies
    problem = WriteLaserFiles(basePath)
    If problem <> "" Then GoTo Finish
    ShowState 0
    ok = True
    mOutcome = "PASS"

Finish:
    Print #mLog, "END," & ok & "," & Replace(problem, ",", ";")
    Close #mLog
    mFault = 0
    ' Nothing may point into a file that is closed next
    For i = 1 To 60
        Set mBody(i) = Nothing
    Next i
    Set mPart = Nothing
    Set mDraw = Nothing
    RunWeldment = problem
    Exit Function

Failed:
    problem = "step " & mStep & ": " & Err.Description
    Resume Finish
End Function

' REJECTED, BLOCKED, FAIL or PASS for the last run
Public Function WeldmentOutcome() As String
    WeldmentOutcome = mOutcome
End Function

' Only for TEST_028: the next run gets one wrong value
' after the cut list is written, to see if it is caught
Public Sub SetWeldmentFault(ByVal n As Long)
    mFault = n
End Sub

' ==========================================
' THE FORM
' ==========================================
Private Function FieldOf( _
    ByVal json As String, _
    ByVal key As String, _
    ByVal field As String) As String

    Dim p As Long
    Dim e As Long
    Dim block As String

    p = InStr(1, json, """" & key & """", vbBinaryCompare)
    If p = 0 Then Err.Raise 5, , "Missing input: " & key
    If field = "" Then
        block = Mid$(json, p + Len(key) + 2)
    Else
        p = InStr(p, json, "{")
        e = InStr(p, json, "}")
        block = Mid$(json, p, e - p + 1)
        p = 0
        Do
            p = InStr(p + 1, block, """" & field & """", vbBinaryCompare)
            If p = 0 Then Exit Do
        Loop Until Left$(LTrim$(Mid$(block, p + Len(field) + 2)), 1) = ":"
        If p = 0 Then
            If InStr("|x|y|z|method|legs|leg|clips|", "|" & field & "|") > 0 Then Exit Function
            Err.Raise 5, , "Missing entry: " & key & " " & field
        End If
        block = Mid$(block, p + Len(field) + 2)
    End If
    block = LTrim$(Mid$(block, InStr(block, ":") + 1))
    If Left$(block, 1) = """" Then
        FieldOf = Mid$(block, 2, InStr(2, block, """") - 2)
    Else
        e = 1
        Do While InStr(",}" & vbCr & vbLf, Mid$(block, e, 1)) = 0
            e = e + 1
        Loop
        FieldOf = Trim$(Left$(block, e - 1))
    End If
End Function

Private Function Num(ByVal json As String, ByVal key As String, _
    ByVal field As String) As Double

    Dim text As String

    text = FieldOf(json, key, field)
    If text = "" Or text Like "*[!0-9.eE+-]*" Then
        Err.Raise 5, , key & " " & field & " is not a number"
    End If
    Num = Val(text)
End Function

Private Function Confirmed(ByVal json As String, ByVal key As String) As String
    Select Case LCase$(FieldOf(json, key, "status"))
        Case "confirmed", "estimated"
        Case "scaled", "guessed"
            Confirmed = key & " "
        Case Else
            Err.Raise 5, , key & " has no valid status"
    End Select
End Function

Private Function ReadForm(ByVal json As String) As String
    Dim i As Long
    Dim k As Long
    Dim s(0 To 2) As Double
    Dim key As String
    Dim open_ As String
    Dim x As Variant
    Dim text As String

    mPartId = FieldOf(json, "part_id", "")
    If mPartId = "" Or mPartId Like "*[!A-Za-z0-9_-]*" Then Err.Raise 5, , "bad part_id"
    If FieldOf(json, "units", "") <> "in" Then Err.Raise 5, , "only inch forms"
    For Each x In Array("material", "assembly_qty", "etch_margin", _
        "etch_weld_lines", "etch_part_name", "etch_match_marks")
        open_ = open_ & Confirmed(json, CStr(x))
    Next x
    mMaterial = FieldOf(json, "material", "value")
    mQty = CLng(Num(json, "assembly_qty", "value"))
    mMargin = Num(json, "etch_margin", "value")
    mAskLines = Answer(json, "etch_weld_lines")
    mAskName = Answer(json, "etch_part_name")
    mAskMarks = Answer(json, "etch_match_marks")

    mN = CLng(Val(FieldOf(json, "plate_count", "")))
    If mN < 1 Or mN > 60 Then Err.Raise 5, , "use 1 to 60 plates"
    For i = 1 To mN
        If FieldOf(json, "plate_" & i, "legs") <> "" Then mBent(i) = True
        If mBent(i) Then mAnyBent = True
    Next i
    mAskBend = False
    If mAnyBent Then
        open_ = open_ & Confirmed(json, "k_factor") & Confirmed(json, "etch_bend_marks")
        mK = Num(json, "k_factor", "value")
        If mK <= 0# Or mK > 0.5 Then Err.Raise 5, , "k_factor must be above 0, up to 0.5"
        mAskBend = Answer(json, "etch_bend_marks")
    End If
    For i = 1 To mN
        key = "plate_" & i
        open_ = open_ & Confirmed(json, key)
        mDesc(i) = FieldOf(json, key, "description")
        mMethod(i) = FieldOf(json, key, "method")
        For k = 0 To 3
            mClip(i, k) = 0#
        Next k
        If mBent(i) Then
            ReadBent json, key, i
        Else
        mAx(i) = 0
        For k = 0 To 2
            mLo(i, k) = Num(json, key, Mid$("xyz", k + 1, 1))
            s(k) = Num(json, key, "d" & Mid$("xyz", k + 1, 1))
            If s(k) <= 0# Then Err.Raise 5, , key & ": every size must be larger than 0"
            mHi(i, k) = mLo(i, k) + s(k)
            If s(k) < s(mAx(i)) Then mAx(i) = k
        Next k
        For k = 0 To 2
            If k <> mAx(i) And s(k) - s(mAx(i)) < TOL Then
                Err.Raise 5, , key & ": the thickness must be the smallest size"
            End If
        Next k
        mLegs = mLegs + 1
        mFirst(i) = mLegs
        mLast(i) = mLegs
        mFixed(i) = mLegs
        mLP(mLegs) = i
        mLAx(mLegs) = mAx(i)
        mLT(mLegs) = -1
        mLAlong(mLegs) = -1
        mLSoft(mLegs, 0) = 1E+30
        mLSoft(mLegs, 1) = 1E+30
        mT(i) = s(mAx(i))
        ' Seen from the edge, along the longer side
        mRun(i) = Dir1(mAx(i))
        If s(Dir2(mAx(i))) > s(mRun(i)) + TOL Then mRun(i) = Dir2(mAx(i))
        For k = 0 To 2
            mFoLo(i, k) = mLo(i, k)
            mFoHi(i, k) = mHi(i, k)
        Next k
        For k = 0 To 2
            mLLo(mLegs, k) = mLo(i, k)
            mLHi(mLegs, k) = mHi(i, k)
        Next k
        ReadClips FieldOf(json, key, "clips"), key, i
        End If
    Next i

    mHoles = CLng(Val(FieldOf(json, "hole_count", "")))
    If mHoles < 0 Or mHoles > 200 Then Err.Raise 5, , "use up to 200 holes"
    For i = 1 To mHoles
        key = "hole_" & i
        open_ = open_ & Confirmed(json, key)
        mHPlate(i) = CLng(Num(json, key, "plate"))
        If mHPlate(i) < 1 Or mHPlate(i) > mN Then Err.Raise 5, , key & ": no such plate"
        mHDia(i) = Num(json, key, "diameter")
        text = FieldOf(json, key, "leg")
        If (text <> "") <> mBent(mHPlate(i)) Then
            Err.Raise 5, , key & ": give the leg for a bent plate only"
        End If
        mHLeg(i) = mFirst(mHPlate(i)) + IIf(text = "", 0, CLng(Val(text)) - 1)
        If mHLeg(i) < mFirst(mHPlate(i)) Or mHLeg(i) > mLast(mHPlate(i)) Then
            Err.Raise 5, , key & ": no such leg"
        End If
        For k = 0 To 2
            text = FieldOf(json, key, Mid$("xyz", k + 1, 1))
            If (text = "") <> (k = mLAx(mHLeg(i))) Then
                Err.Raise 5, , key & ": give the two directions of the plate"
            End If
            mHAt(i, k) = Val(text)
            mHFlat(i, k) = Val(text)
        Next k
    Next i
    NameFeatures
    If open_ <> "" Then ReadForm = "Confirm these inputs first: " & Trim$(open_)
End Function

' "+y" -> axis and sign
' Feature names that say what the piece is: 1/4 RIB -> RIB 1
Private Sub NameFeatures()
    Dim i As Long
    Dim k As Long
    Dim n As Long
    Dim word(1 To 60) As String

    For i = 1 To mN
        word(i) = UCase$(Trim$(mDesc(i)))
        If word(i) Like "#*" And InStr(word(i), " ") > 0 Then word(i) = Trim$(Mid$(word(i), InStr(word(i), " ")))
        word(i) = Replace(Replace(word(i), "/", "-"), "@", "-")
        If word(i) = "" Then word(i) = "PLATE"
    Next i
    For i = 1 To mN
        n = 0
        For k = 1 To i
            If word(k) = word(i) Then n = n + 1
        Next k
        mFeat(i) = word(i) & " " & n
    Next i
End Sub

Private Function AxisOf(ByVal text As String, ByRef sign As Long) As Long
    text = LCase$(Trim$(text))
    sign = 1
    If Left$(text, 1) = "-" Then sign = -1
    If Left$(text, 1) = "-" Or Left$(text, 1) = "+" Then text = Mid$(text, 2)
    AxisOf = InStr("xyz", text) - 1
    If Len(text) <> 1 Or AxisOf < 0 Then Err.Raise 5, , "a direction is written like +x"
End Function

' "0.5 -y -z" cuts 0.5 x 0.5 off the corner at low y, low z
Private Sub ReadClips(ByVal text As String, ByVal key As String, ByVal i As Long)
    Dim part As Variant
    Dim w As Variant
    Dim c As Variant
    Dim a1 As Long
    Dim a2 As Long
    Dim s1 As Long
    Dim s2 As Long
    Dim u As Long
    Dim v As Long
    Dim n As Long

    If text = "" Then Exit Sub
    u = Dir1(mAx(i))
    v = Dir2(mAx(i))
    For Each part In Split(text, ",")
        c = Split(Trim$(part), " ")
        If UBound(c) <> 2 Then Err.Raise 5, , key & ": a cut corner is written like 0.5 -y -z"
        a1 = AxisOf(c(1), s1)
        a2 = AxisOf(c(2), s2)
        If a1 = a2 Or a1 = mAx(i) Or a2 = mAx(i) Then
            Err.Raise 5, , key & ": a cut corner needs the two directions of the plate"
        End If
        If c(0) = "" Or c(0) Like "*[!0-9.]*" Or Val(c(0)) <= 0# Then Err.Raise 5, , key & ": bad cut corner"
        If a1 = v Then
            n = s1
            s1 = s2
            s2 = n
        End If
        mClip(i, CornerNo(s1 > 0, s2 > 0)) = Val(c(0))
    Next part
    If mClip(i, 0) + mClip(i, 1) >= mHi(i, u) - mLo(i, u) - TOL Or _
        mClip(i, 3) + mClip(i, 2) >= mHi(i, u) - mLo(i, u) - TOL Or _
        mClip(i, 0) + mClip(i, 3) >= mHi(i, v) - mLo(i, v) - TOL Or _
        mClip(i, 1) + mClip(i, 2) >= mHi(i, v) - mLo(i, v) - TOL Then
        Err.Raise 5, , key & ": the cut corners leave no edge"
    End If
End Sub

Private Function CornerNo(ByVal highU As Boolean, ByVal highV As Boolean) As Long
    If highV Then CornerNo = IIf(highU, 2, 3) Else CornerNo = IIf(highU, 1, 0)
End Function

' Cut corner of leg g where one end of k meets one end of o
Private Function CutAt(ByVal g As Long, ByVal k As Long, ByVal high As Boolean, _
    ByVal o As Long, ByVal highO As Boolean) As Double

    If mBent(mLP(g)) Or k = o Or k = mLAx(g) Or o = mLAx(g) Then Exit Function
    If k = Dir1(mLAx(g)) Then
        CutAt = mClip(mLP(g), CornerNo(high, highO))
    Else
        CutAt = mClip(mLP(g), CornerNo(highO, high))
    End If
End Function

' The end of leg g along k, on its face at one end of axis t
Private Function EdgeEnd(ByVal g As Long, ByVal k As Long, ByVal high As Boolean, _
    ByVal t As Long, ByVal side As Long) As Double

    If high Then
        EdgeEnd = mLHi(g, k) - CutAt(g, k, True, t, side > 0)
    Else
        EdgeEnd = mLLo(g, k) + CutAt(g, k, False, t, side > 0)
    End If
End Function

' Where the metal of leg g ends along k, on the line at
' this place across it
Private Function LineEnd(ByVal g As Long, ByVal k As Long, ByVal high As Boolean, _
    ByVal across As Long, ByVal fixed As Double) As Double

    Dim c As Double
    Dim d As Double

    c = CutAt(g, k, high, across, False) - (fixed - mLLo(g, across))
    d = CutAt(g, k, high, across, True) - (mLHi(g, across) - fixed)
    If d > c Then c = d
    If c < 0# Then c = 0#
    LineEnd = IIf(high, mLHi(g, k) - c, mLLo(g, k) + c)
End Function

' True if two legs of different pieces touch with a face.
' t is the axis of the touch, s = 1 if b lies above a
Private Function Joint(ByVal a As Long, ByVal b As Long, ByRef t As Long, ByRef s As Long) As Boolean
    Dim k As Long
    Dim n As Long
    Dim over As Double

    If mLP(a) = mLP(b) Then Exit Function
    For k = 0 To 2
        over = Overlap(a, b, k)
        If Abs(over) <= TOL Then
            n = n + 1
            t = k
        ElseIf over < 0# Then
            Exit Function
        End If
    Next k
    If n <> 1 Then Exit Function
    s = IIf(Abs(mLHi(a, t) - mLLo(b, t)) <= TOL, 1, -1)
    For k = 0 To 2
        If k <> t Then
            If JointEnd(a, b, k, True, t, s) - JointEnd(a, b, k, False, t, s) <= TOL Then Exit Function
        End If
    Next k
    Joint = True
End Function

' The common part of both edges in a joint
Private Function JointEnd(ByVal a As Long, ByVal b As Long, ByVal k As Long, _
    ByVal high As Boolean, ByVal t As Long, ByVal s As Long) As Double

    Dim p As Double
    Dim q As Double

    p = EdgeEnd(a, k, high, t, s)
    q = EdgeEnd(b, k, high, t, -s)
    If high Then JointEnd = IIf(p < q, p, q) Else JointEnd = IIf(p > q, p, q)
End Function

' Corners of a flat plate, one after the other
Private Function PlateCorners(ByVal i As Long, ByRef pu() As Double, ByRef pv() As Double) As Long
    Dim k As Long
    Dim n As Long
    Dim t As Long
    Dim u As Double
    Dim v As Double
    Dim c As Double
    Dim alongU As Boolean

    For k = 0 To 3
        u = IIf(k = 1 Or k = 2, mHi(i, Dir1(mAx(i))), mLo(i, Dir1(mAx(i))))
        v = IIf(k >= 2, mHi(i, Dir2(mAx(i))), mLo(i, Dir2(mAx(i))))
        c = mClip(i, k)
        For t = 0 To IIf(c > 0#, 1, 0)
            pu(n) = u
            pv(n) = v
            If c > 0# Then
                ' At corners 0 and 2 the walk arrives along v
                alongU = ((k Mod 2 = 1) = (t = 0))
                If alongU Then
                    pu(n) = u + IIf(k = 1 Or k = 2, -c, c)
                Else
                    pv(n) = v + IIf(k >= 2, -c, c)
                End If
            End If
            n = n + 1
        Next t
    Next k
    PlateCorners = n
End Function

' True if a plate with cut corners, standing across a bend,
' reaches into its metal
Private Function CutInBend(ByVal b As Long, ByVal i As Long) As Boolean
    Dim x(0 To 20) As Double
    Dim y(0 To 20) As Double
    Dim n As Long
    Dim k As Long
    Dim j As Long
    Dim u As Long
    Dim v As Long
    Dim q As Long
    Dim g As Long
    Dim outer As Double
    Dim area As Double
    Dim nearest As Double
    Dim farthest As Double
    Dim d As Double
    Dim f As Double

    g = mBLeg(b)
    q = mAx(i)
    If IIf(mHi(i, q) < mLHi(g, q), mHi(i, q), mLHi(g, q)) - _
        IIf(mLo(i, q) > mLLo(g, q), mLo(i, q), mLLo(g, q)) <= TOL Then Exit Function
    outer = mR(mBP(b)) + mT(mBP(b))
    u = Dir1(q)
    v = Dir2(q)
    n = PlateCorners(i, x, y)
    For k = 0 To n - 1
        x(k) = BendWay(b, u) * (x(k) - mBC(b, u))
        y(k) = BendWay(b, v) * (y(k) - mBC(b, v))
    Next k
    CutSide x, y, n, 0#, False
    CutSide x, y, n, outer, True
    CutSide y, x, n, 0#, False
    CutSide y, x, n, outer, True
    If n < 3 Then Exit Function
    nearest = 1000000#
    For k = 0 To n - 1
        j = (k + 1) Mod n
        area = area + (x(k) * y(j) - x(j) * y(k)) / 2#
        d = Sqr(x(k) ^ 2 + y(k) ^ 2)
        If d > farthest Then farthest = d
        If Abs(x(k) - x(j)) + Abs(y(k) - y(j)) > TOL Then
            f = LineGap(0#, 0#, x(k), y(k), x(j), y(j))
            If f < nearest Then nearest = f
        End If
    Next k
    If Abs(area) <= TOL * TOL Then Exit Function
    CutInBend = (nearest < outer - TOL And farthest > mR(mBP(b)) + TOL)
End Function

' Keeps the part of a polygon on one side of p = limit
Private Sub CutSide(ByRef p() As Double, ByRef q() As Double, ByRef n As Long, _
    ByVal limit As Double, ByVal keepLow As Boolean)

    Dim a(0 To 20) As Double
    Dim b(0 To 20) As Double
    Dim m2 As Long
    Dim k As Long
    Dim j As Long
    Dim f As Double

    For k = 0 To n - 1
        j = (k + 1) Mod n
        If (p(k) <= limit) = keepLow Or p(k) = limit Then
            a(m2) = p(k)
            b(m2) = q(k)
            m2 = m2 + 1
        End If
        If (p(k) - limit) * (p(j) - limit) < 0# Then
            f = (limit - p(k)) / (p(j) - p(k))
            a(m2) = limit
            b(m2) = q(k) + f * (q(j) - q(k))
            m2 = m2 + 1
        End If
    Next k
    n = m2
    For k = 0 To n - 1
        p(k) = a(k)
        q(k) = b(k)
    Next k
End Sub

Private Function HasClips(ByVal i As Long) As Boolean
    HasClips = (mClip(i, 0) + mClip(i, 1) + mClip(i, 2) + mClip(i, 3) > 0#)
End Function

' A bent piece: the path runs on face A from corner to
' corner, the material lies on one side of it. Every
' bend is 90 degrees
Private Sub ReadBent(ByVal json As String, ByVal key As String, ByVal i As Long)
    Dim part As Variant
    Dim n As Long
    Dim k As Long
    Dim c As Long
    Dim ax(0 To 8) As Long
    Dim sg(0 To 8) As Long
    Dim size(0 To 8) As Double
    Dim outside(0 To 8) As Boolean
    Dim back(0 To 1) As Double
    Dim ta As Long
    Dim ts As Long
    Dim ls As Double
    Dim dev As Double
    Dim allow As Double
    Dim a As Double
    Dim b As Double
    Dim text As String

    mT(i) = Num(json, key, "thickness")
    mR(i) = Num(json, key, "radius")
    ls = Num(json, key, "length")
    If mT(i) <= 0# Or mR(i) <= 0# Or ls <= 0# Then Err.Raise 5, , key & ": every size must be larger than 0"
    mRun(i) = AxisOf(FieldOf(json, key, "run"), k)
    ta = AxisOf(FieldOf(json, key, "side"), ts)
    For k = 0 To 2
        mCorner(i, 0, k) = Num(json, key, Mid$("xyz", k + 1, 1))
    Next k
    part = Split(FieldOf(json, key, "legs"), ",")
    n = UBound(part) + 1
    If n < 2 Or n > 8 Then Err.Raise 5, , key & ": legs needs 2 to 8 entries"
    For c = 0 To n - 1
        text = Trim$(part(c))
        If InStr(text, " ") = 0 Then Err.Raise 5, , key & ": a leg is written like +y 6"
        ax(c) = AxisOf(Left$(text, InStr(text, " ") - 1), sg(c))
        text = Trim$(Mid$(text, InStr(text, " ") + 1))
        If text = "" Or text Like "*[!0-9.]*" Then Err.Raise 5, , key & ": bad leg length"
        size(c) = Val(text)
    Next c

    allow = PI / 2# * (mR(i) + mK * mT(i))
    mFirst(i) = mLegs + 1
    For c = 0 To n - 1
        If ax(c) = ta Or ax(c) = mRun(i) Or ta = mRun(i) Then
            Err.Raise 5, , key & ": leg, side and run must be three different directions"
        End If
        back(0) = 0#
        back(1) = 0#
        If c > 0 Then back(0) = mR(i) + IIf(outside(c - 1), mT(i), 0#)
        If c < n - 1 Then
            If ax(c + 1) <> ta Then Err.Raise 5, , key & ": legs are not at 90 degrees"
            outside(c) = (sg(c + 1) = ts)
            back(1) = mR(i) + IIf(outside(c), mT(i), 0#)
        End If
        If size(c) - back(0) - back(1) <= TOL Then Err.Raise 5, , key & ": a leg is shorter than its bends"
        mLegs = mLegs + 1
        mLP(mLegs) = i
        mLAx(mLegs) = ta
        mLT(mLegs) = ts
        mLAlong(mLegs) = ax(c)
        mLSign(mLegs) = sg(c)
        mLDev(mLegs) = dev
        mLLo(mLegs, mRun(i)) = mCorner(i, 0, mRun(i))
        mLHi(mLegs, mRun(i)) = mCorner(i, 0, mRun(i)) + ls
        a = mCorner(i, c, ax(c)) + sg(c) * back(0)
        b = mCorner(i, c, ax(c)) + sg(c) * (size(c) - back(1))
        mLSoft(mLegs, 0) = IIf(c > 0, a, 1E+30)
        mLSoft(mLegs, 1) = IIf(c < n - 1, b, 1E+30)
        mLLo(mLegs, ax(c)) = IIf(a < b, a, b)
        mLHi(mLegs, ax(c)) = IIf(a < b, b, a)
        a = mCorner(i, c, ta)
        b = a + ts * mT(i)
        mLLo(mLegs, ta) = IIf(a < b, a, b)
        mLHi(mLegs, ta) = IIf(a < b, b, a)
        dev = dev + size(c) - back(0) - back(1)
        For k = 0 To 2
            mCorner(i, c + 1, k) = mCorner(i, c, k)
        Next k
        mCorner(i, c + 1, ax(c)) = mCorner(i, c, ax(c)) + sg(c) * size(c)
        If c < n - 1 Then
            mBends = mBends + 1
            mBP(mBends) = i
            mBLeg(mBends) = mLegs
            mBOut(mBends) = outside(c)
            mBDev(mBends) = dev + allow / 2#
            For k = 0 To 2
                mBC(mBends, k) = mCorner(i, c + 1, k)
            Next k
            mBC(mBends, ax(c)) = mBC(mBends, ax(c)) - sg(c) * back(1)
            mBC(mBends, ax(c + 1)) = mBC(mBends, ax(c + 1)) + sg(c + 1) * back(1)
            dev = dev + allow
            ta = ax(c)
            ts = IIf(outside(c), -sg(c), sg(c))
        End If
    Next c
    mLast(i) = mLegs
    mFixed(i) = mFirst(i)
    mDevLen(i) = dev
    For k = 0 To 2
        mFoLo(i, k) = mLLo(mFirst(i), k)
        mFoHi(i, k) = mLHi(mFirst(i), k)
        For c = mFirst(i) + 1 To mLast(i)
            If mLLo(c, k) < mFoLo(i, k) Then mFoLo(i, k) = mLLo(c, k)
            If mLHi(c, k) > mFoHi(i, k) Then mFoHi(i, k) = mLHi(c, k)
        Next c
        For c = 1 To mBends
            If mBP(c) = i And k <> mRun(i) Then
                a = BendSquare(c, k, False)
                b = BendSquare(c, k, True)
                If a < mFoLo(i, k) Then mFoLo(i, k) = a
                If b > mFoHi(i, k) Then mFoHi(i, k) = b
            End If
        Next c
    Next k
    For c = mFirst(i) To mLast(i)
        For k = c + 2 To mLast(i)
            If Overlap(c, k, 0) > TOL And Overlap(c, k, 1) > TOL And Overlap(c, k, 2) > TOL Then
                Err.Raise 5, , key & ": it runs into itself"
            End If
        Next k
    Next c
End Sub

' Direction from the centre of a bend to its metal
Private Function BendWay(ByVal b As Long, ByVal k As Long) As Long
    If k = mLAlong(mBLeg(b)) Then
        BendWay = mLSign(mBLeg(b))
    Else
        BendWay = -mLSign(mBLeg(b) + 1)
    End If
End Function

Private Function BendSquare(ByVal b As Long, ByVal k As Long, ByVal high As Boolean) As Double
    Dim e As Double

    If k = mRun(mBP(b)) Then
        BendSquare = IIf(high, mLHi(mBLeg(b), k), mLLo(mBLeg(b), k))
        Exit Function
    End If
    e = mBC(b, k) + BendWay(b, k) * (mR(mBP(b)) + mT(mBP(b)))
    If (e > mBC(b, k)) = high Then BendSquare = e Else BendSquare = mBC(b, k)
End Function

' True if a box reaches into the metal of a bend
Private Function InBend(ByVal b As Long, ByRef lo() As Double, ByRef hi() As Double) As Boolean
    Dim k As Long
    Dim p1 As Double
    Dim p2 As Double
    Dim d As Double
    Dim outer As Double
    Dim nearest As Double
    Dim farthest As Double

    outer = mR(mBP(b)) + mT(mBP(b))
    For k = 0 To 2
        If k = mRun(mBP(b)) Then
            p1 = IIf(lo(k) > mLLo(mBLeg(b), k), lo(k), mLLo(mBLeg(b), k))
            p2 = IIf(hi(k) < mLHi(mBLeg(b), k), hi(k), mLHi(mBLeg(b), k))
            If p2 - p1 <= TOL Then Exit Function
        Else
            p1 = BendWay(b, k) * (lo(k) - mBC(b, k))
            p2 = BendWay(b, k) * (hi(k) - mBC(b, k))
            If p2 < p1 Then
                d = p1
                p1 = p2
                p2 = d
            End If
            If p1 < 0# Then p1 = 0#
            If p2 > outer Then p2 = outer
            If p2 - p1 <= TOL Then Exit Function
            nearest = nearest + p1 ^ 2
            farthest = farthest + p2 ^ 2
        End If
    Next k
    InBend = (Sqr(nearest) < outer - TOL And Sqr(farthest) > mR(mBP(b)) + TOL)
End Function

Private Function Answer(ByVal json As String, ByVal key As String) As Boolean
    Select Case FieldOf(json, key, "value")
        Case "yes"
            Answer = True
        Case "no"
        Case Else
            Err.Raise 5, , key & ": answer yes or no"
    End Select
End Function

' ==========================================
' BUILD: one separate body for each plate
' ==========================================
Private Function BuildPlates() As String
    Dim i As Long
    Dim ft As Object
    Dim mat As String

    Set mPart = mApp.NewPart
    Set mPart = mApp.ActiveDoc
    If mPart Is Nothing Then
        BuildPlates = "no new part"
        Exit Function
    End If
    For i = 1 To mN
        If mBent(i) Then
            BuildPlates = BuildBent(i)
            If BuildPlates <> "" Then Exit Function
            GoTo NextPlate
        End If
        BuildPlates = BuildFlat(i)
        If BuildPlates <> "" Then Exit Function
NextPlate:
    Next i

    Set ft = mPart.FeatureManager.InsertWeldmentFeature
    If ft Is Nothing Then
        BuildPlates = "no weldment feature, so no cut list"
        Exit Function
    End If
    Select Case mMaterial
        Case "A36"
            mat = "ASTM A36 Steel"
        Case "304"
            mat = "AISI 304"
        Case "5052-H32"
            mat = "5052-H32"
        Case Else
            BuildPlates = "unknown material " & mMaterial
            Exit Function
    End Select
    mPart.SetMaterialPropertyName2 "", "solidworks materials", mat
    mPart.ForceRebuild3 False
End Function

' A sketch plane at a place along one axis. Pieces that start at
' the same place share it, so the tree stays short
Private Function PlaneAt(ByVal ax As Long, ByVal place As Double, ByVal make As Boolean) As String
    Dim nm As String
    Dim ft As Object

    If Abs(place) < TOL Then
        PlaneAt = Array("Right Plane", "Top Plane", "Front Plane")(ax)
        Exit Function
    End If
    nm = "AT " & Mid$("XYZ", ax + 1, 1) & " " & N4(place)
    If Not mPart.FeatureByName(nm) Is Nothing Then
        PlaneAt = nm
        Exit Function
    End If
    If Not make Then Exit Function
    mPart.ClearSelection2 True
    mPart.FeatureByName(Array("Right Plane", "Top Plane", "Front Plane")(ax)).Select2 False, 0
    Set ft = mPart.FeatureManager.InsertRefPlane(8 + IIf(place < 0#, 256, 0), Abs(place) * M, 0, 0, 0, 0)
    If ft Is Nothing Then Exit Function
    ft.Name = nm
    mPart.ClearSelection2 True
    mPart.FeatureByName(nm).Select2 False, 0
    mPart.BlankRefGeom
    mPart.ClearSelection2 True
    PlaneAt = nm
End Function

' A flat plate is a base flange too, so that it has a
' flat pattern and a thickness from the sheet metal settings.
' The outline and its holes are one sketch
Private Function BuildFlat(ByVal i As Long) As String
    Dim h As Long
    Dim u As Long
    Dim v As Long
    Dim k As Long
    Dim n As Long
    Dim t As Long
    Dim plane As String
    Dim place As Double
    Dim sk As Object
    Dim skName As String
    Dim ft As Object
    Dim cba As Object
    Dim done As Boolean
    Dim c(0 To 8, 0 To 1) As Double
    Dim pu(0 To 8) As Double
    Dim pv(0 To 8) As Double
    Dim p(0 To 2) As Double
    Dim q As Variant

    u = Dir1(mAx(i))
    v = Dir2(mAx(i))
    place = mLo(i, mAx(i))
    plane = PlaneAt(mAx(i), place, False)
    If plane = "" Then
        place = mHi(i, mAx(i))
        plane = PlaneAt(mAx(i), place, False)
    End If
    If plane = "" Then
        place = mLo(i, mAx(i))
        plane = PlaneAt(mAx(i), place, True)
    End If
    If plane = "" Then
        BuildFlat = "no sketch plane for plate " & i
        Exit Function
    End If
    mPart.ClearSelection2 True
    mPart.FeatureByName(plane).Select2 False, 0
    mPart.SketchManager.InsertSketch True
    Set sk = mPart.GetActiveSketch2
    mPart.SetAddToDB True
    n = PlateCorners(i, pu, pv)
    p(mAx(i)) = place
    For k = 0 To n - 1
        p(u) = pu(k)
        p(v) = pv(k)
        q = InSketch(sk, p)
        c(k, 0) = q(0)
        c(k, 1) = q(1)
    Next k
    For k = 0 To n - 1
        mPart.SketchManager.CreateLine c(k, 0), c(k, 1), 0#, _
            c((k + 1) Mod n, 0), c((k + 1) Mod n, 1), 0#
    Next k
    For h = 1 To mHoles
        If mHPlate(h) = i Then
            p(u) = mHAt(h, u)
            p(v) = mHAt(h, v)
            q = InSketch(sk, p)
            mPart.SketchManager.CreateCircleByRadius q(0), q(1), 0#, mHDia(h) / 2# * M
        End If
    Next h
    mPart.SetAddToDB False

    If mFault = 4 And i = mN Then
        ' Only for TEST_028: a plain solid instead of sheet metal
        Set ft = mPart.FeatureManager.FeatureExtrusion3(True, False, place <> mLo(i, mAx(i)), 0, 0, _
            mT(i) * M, 0#, False, False, False, False, 0#, 0#, False, False, False, False, _
            False, False, False, 0, 0#, False)
        ft.Name = mFeat(i)
        Exit Function
    End If

    mPart.SketchManager.InsertSketch True
    skName = LastSketch(mPart).Name
    For t = 0 To 3
        mPart.ClearSelection2 True
        mPart.FeatureByName(skName).Select2 False, 0
        Set cba = mPart.FeatureManager.CreateCustomBendAllowance()
        cba.KFactor = mK
        Set ft = Nothing
        Set ft = mPart.FeatureManager.InsertSheetMetalBaseFlange2( _
            mT(i) * M, (t Mod 2 = 1), mT(i) * M, 0#, 0#, (t >= 2), 0, 0, 1, cba, _
            True, 2, 0.0001, 0.0001, 0.5, True, False, True, True)
        If Not ft Is Nothing Then
            done = HasFlatBody(i)
            If done Then Exit For
            mPart.ClearSelection2 True
            ft.Select2 False, 0
            mPart.Extension.DeleteSelection2 0
        End If
    Next t
    If Not done Then
        BuildFlat = "plate " & i & " was not built as sheet metal"
        Exit Function
    End If
    ft.Name = mFeat(i)
    BuildFlat = OwnThickness(i)
End Function

' Every new sheet metal body changes the default thickness of
' the whole part, and bodies without a value of their own
' follow it at the next rebuild. At the end the default is that
' of the last piece, so every piece that differs from the last
' one gets its own value. The others stay on the default: a
' first plate with its own value lost its flat pattern
Private Function OwnThickness(ByVal i As Long) As String
    Dim ft As Object
    Dim last As Object
    Dim sd As Object

    If Abs(mT(i) - mT(mN)) < TOL And Abs(RadiusOf(i) - RadiusOf(mN)) < TOL Then Exit Function
    Set ft = mPart.FirstFeature
    Do While Not ft Is Nothing
        If ft.GetTypeName2 = "SheetMetal" Then Set last = ft
        Set ft = ft.GetNextFeature
    Loop
    If last Is Nothing Then
        OwnThickness = "plate " & i & " has no sheet metal feature"
        Exit Function
    End If
    Set sd = last.GetDefinition
    If Not sd.AccessSelections(mPart, Nothing) Then
        OwnThickness = "the sheet metal settings of plate " & i & " did not open"
        Exit Function
    End If
    sd.SetOverrideDefaultParameter True
    sd.Thickness = mT(i) * M
    sd.BendRadius = RadiusOf(i) * M
    If Not last.ModifyDefinition(sd, mPart, Nothing) Then
        sd.ReleaseSelectionAccess
        OwnThickness = "plate " & i & " did not take its own thickness"
    End If
End Function

Private Function RadiusOf(ByVal i As Long) As Double
    RadiusOf = IIf(mBent(i), mR(i), mT(i))
End Function

Private Function HasFlatBody(ByVal i As Long) As Boolean
    Dim vb As Variant
    Dim b As Variant
    Dim lo(0 To 2) As Double
    Dim hi(0 To 2) As Double
    Dim k As Long
    Dim ok As Boolean

    vb = mPart.GetBodies2(0, False)
    If Not IsArray(vb) Then Exit Function
    For Each b In vb
        BodyBox b, lo, hi
        ok = b.IsSheetMetal
        For k = 0 To 2
            If Abs(lo(k) - mLo(i, k)) > 0.001 Or Abs(hi(k) - mHi(i, k)) > 0.001 Then ok = False
        Next k
        If ok Then HasFlatBody = True
    Next b
End Function

' A real sheet metal body with its own flat pattern. The
' two switches of the base flange are tried until the body
' is where the form wants it
Private Function BuildBent(ByVal i As Long) As String
    Dim c As Long
    Dim h As Long
    Dim n As Long
    Dim t As Long
    Dim k As Long
    Dim start As Double
    Dim sk As Object
    Dim skName As String
    Dim ft As Object
    Dim cba As Object
    Dim b As Object
    Dim fc As Variant
    Dim nv As Variant
    Dim cp As Variant
    Dim hit As Object
    Dim p(0 To 2) As Double
    Dim a As Variant
    Dim z As Variant

    n = mLast(i) - mFirst(i) + 1
    start = mCorner(i, 0, mRun(i))
    skName = PlaneAt(mRun(i), start, True)
    If skName = "" Then
        BuildBent = "no start plane for plate " & i
        Exit Function
    End If
    mPart.ClearSelection2 True
    mPart.FeatureByName(skName).Select2 False, 0
    mPart.SketchManager.InsertSketch True
    Set sk = mPart.GetActiveSketch2
    mPart.SetAddToDB True
    For c = 0 To n - 1
        For k = 0 To 2
            p(k) = mCorner(i, c, k)
        Next k
        a = InSketch(sk, p)
        For k = 0 To 2
            p(k) = mCorner(i, c + 1, k)
        Next k
        z = InSketch(sk, p)
        mPart.SketchManager.CreateLine a(0), a(1), 0#, z(0), z(1), 0#
    Next c
    mPart.SetAddToDB False
    mPart.SketchManager.InsertSketch True
    skName = LastSketch(mPart).Name

    For t = 0 To 3
        mPart.ClearSelection2 True
        mPart.FeatureByName(skName).Select2 False, 0
        Set cba = mPart.FeatureManager.CreateCustomBendAllowance()
        cba.KFactor = mK
        Set ft = Nothing
        Set ft = mPart.FeatureManager.InsertSheetMetalBaseFlange2( _
            mT(i) * M, (t Mod 2 = 1), mR(i) * M, _
            (mFoHi(i, mRun(i)) - mFoLo(i, mRun(i))) * M, 0#, (t >= 2), 0, 0, 1, cba, _
            True, 2, 0.0001, 0.0001, 0.5, True, False, True, True)
        If Not ft Is Nothing Then
            Set b = FoldedBody(i)
            If Not b Is Nothing Then Exit For
            mPart.ClearSelection2 True
            ft.Select2 False, 0
            mPart.Extension.DeleteSelection2 0
        End If
    Next t
    If b Is Nothing Then
        BuildBent = "plate " & i & " could not be bent as written"
        Exit Function
    End If
    ft.Name = mFeat(i)
    BuildBent = OwnThickness(i)
    If BuildBent <> "" Then Exit Function

    For h = 1 To mHoles
        If mHPlate(h) = i Then
            c = mHLeg(h)
            For k = 0 To 2
                p(k) = mHAt(h, k)
            Next k
            p(mLAx(c)) = IIf(mLT(c) > 0, mLLo(c, mLAx(c)), mLHi(c, mLAx(c)))
            Set hit = Nothing
            Set b = FoldedBody(i)
            For Each fc In b.GetFaces
                If fc.GetSurface.IsPlane Then
                    nv = fc.Normal
                    If nv(mLAx(c)) * mLT(c) < -0.999 Then
                        cp = fc.GetClosestPointOn(p(0) * M, p(1) * M, p(2) * M)
                        If Abs(cp(0) / M - p(0)) + Abs(cp(1) / M - p(1)) + Abs(cp(2) / M - p(2)) < TOL Then Set hit = fc
                    End If
                End If
            Next fc
            If hit Is Nothing Then
                BuildBent = "no face for hole " & h
                Exit Function
            End If
            mPart.ClearSelection2 True
            hit.Select4 False, Nothing
            mPart.SketchManager.InsertSketch True
            Set sk = mPart.GetActiveSketch2
            mPart.SetAddToDB True
            a = InSketch(sk, p)
            mPart.SketchManager.CreateCircleByRadius a(0), a(1), 0#, mHDia(h) / 2# * M
            mPart.SetAddToDB False
            mPart.SketchManager.InsertSketch True
            skName = LastSketch(mPart).Name
            For t = 0 To 1
                mPart.ClearSelection2 True
                mPart.FeatureByName(skName).Select2 False, 0
                Set ft = Nothing
                Set ft = mPart.FeatureManager.FeatureCut3( _
                    True, False, t = 1, 0, 0, mT(i) * M, mT(i) * M, _
                    False, False, False, False, 0, 0, False, False, _
                    False, False, False, True, True, True, True, _
                    False, 0, 0, False)
                If Not ft Is Nothing Then Exit For
            Next t
            If ft Is Nothing Then
                BuildBent = "hole " & h & " was not cut"
                Exit Function
            End If
            ft.Name = "HOLE " & h
        End If
    Next h
End Function

Private Sub BodyBox(ByVal b As Object, ByRef lo() As Double, ByRef hi() As Double)
    Dim k As Long
    Dim x As Double
    Dim y As Double
    Dim z As Double
    Dim ok As Boolean

    For k = 0 To 2
        ok = b.GetExtremePoint(IIf(k = 0, 1#, 0#), IIf(k = 1, 1#, 0#), IIf(k = 2, 1#, 0#), x, y, z)
        hi(k) = Choose(k + 1, x, y, z) / M
        ok = b.GetExtremePoint(IIf(k = 0, -1#, 0#), IIf(k = 1, -1#, 0#), IIf(k = 2, -1#, 0#), x, y, z)
        lo(k) = Choose(k + 1, x, y, z) / M
    Next k
End Sub

' The body that fills the folded box and whose bends lie
' in the right corners
Private Function FoldedBody(ByVal i As Long) As Object
    Dim vb As Variant
    Dim b As Variant
    Dim lo(0 To 2) As Double
    Dim hi(0 To 2) As Double
    Dim k As Long
    Dim ok As Boolean

    vb = mPart.GetBodies2(0, False)
    If Not IsArray(vb) Then Exit Function
    For Each b In vb
        BodyBox b, lo, hi
        ok = True
        For k = 0 To 2
            If Abs(lo(k) - mFoLo(i, k)) > 0.001 Or Abs(hi(k) - mFoHi(i, k)) > 0.001 Then ok = False
        Next k
        If ok Then ok = BendsFit(b, i, False)
        If ok Then
            Set FoldedBody = b
            Exit Function
        End If
    Next b
End Function

' Every bend of the form needs an inner and an outer
' cylinder at its centre. With note the cylinders are written
Private Function BendsFit(ByVal b As Object, ByVal i As Long, ByVal note As Boolean) As Boolean
    Dim fc As Variant
    Dim sr As Variant
    Dim x As Long
    Dim k As Long
    Dim n As Long
    Dim want As Long
    Dim d As Double

    For x = 1 To mBends
        If mBP(x) = i Then want = want + 2
    Next x
    For Each fc In b.GetFaces
        If fc.GetSurface.IsCylinder Then
            sr = fc.GetSurface.CylinderParams
            If Abs(sr(3 + mRun(i))) > 0.999 Then
                If note Then
                    Print #mLog, "BEND," & i & "," & N4(sr(0) / M) & "," & N4(sr(1) / M) & "," & _
                        N4(sr(2) / M) & "," & N4(sr(6) / M)
                End If
                For x = 1 To mBends
                    If mBP(x) = i Then
                        d = 0#
                        For k = 0 To 2
                            If k <> mRun(i) Then d = d + Abs(sr(k) / M - mBC(x, k))
                        Next k
                        If d < 0.001 And (Abs(sr(6) / M - mR(i)) < 0.001 Or _
                            Abs(sr(6) / M - mR(i) - mT(i)) < 0.001) Then n = n + 1
                    End If
                Next x
            End If
        End If
    Next fc
    BendsFit = (n = want)
End Function

' ==========================================
' FLAT PATTERNS, one configuration for each body
' ==========================================
Private Function Unfold() As String
    Dim flats(1 To 120) As String
    Dim j As Long
    Dim found As Boolean
    Dim ft As Object
    Dim sb As Object
    Dim n As Long
    Dim i As Long
    Dim g As Long
    Dim k As Long
    Dim h As Long
    Dim b As Variant
    Dim lo(0 To 2) As Double
    Dim hi(0 To 2) As Double
    Dim wl(0 To 2) As Double
    Dim wh(0 To 2) As Double
    Dim ok As Boolean

    n = 0
    mCfg = mPart.ConfigurationManager.ActiveConfiguration.Name
    Set ft = mPart.FirstFeature
    Do While Not ft Is Nothing
        If ft.GetTypeName2 = "FlatPattern" Then KeepFlat flats, n, ft.Name
        Set sb = ft.GetFirstSubFeature
        Do While Not sb Is Nothing
            If sb.GetTypeName2 = "FlatPattern" Then KeepFlat flats, n, sb.Name
            Set sb = sb.GetNextSubFeature
        Loop
        Set ft = ft.GetNextFeature
    Loop
    If n = 0 Then
        Unfold = "no flat pattern in the part"
        Exit Function
    End If

    For j = 1 To n
        mPart.ShowConfiguration2 mCfg
        If mPart.ConfigurationManager.AddConfiguration2(FLAT_CFG & " " & j, "Flat pattern", "", 0, mCfg, "", True) Is Nothing Then
            Unfold = "no configuration for a flat pattern"
            Exit Function
        End If
        Set ft = Nothing
        Set ft = mPart.FeatureByName(flats(j))
        ok = ft.SetSuppression2(1, 1, Nothing)
        mPart.ForceRebuild3 False
        HideSketches ft
        found = False
        For Each b In mPart.GetBodies2(0, False)
            BodyBox b, lo, hi
            For i = 1 To mN
                If mBent(i) And mFlatName(i) = "" Then
                    For g = mFirst(i) To mLast(i)
                        FlatBox i, g, wl, wh
                        ok = (mFlatName(i) = "")
                        For k = 0 To 2
                            If Abs(lo(k) - wl(k)) > 0.001 Or Abs(hi(k) - wh(k)) > 0.001 Then ok = False
                        Next k
                        If ok Then
                            found = True
                            mFlatName(i) = b.Name
                            mFlatCfg(i) = FLAT_CFG & " " & j
                            mFixed(i) = g
                            mAx(i) = mLAx(g)
                            For k = 0 To 2
                                mLo(i, k) = lo(k)
                                mHi(i, k) = hi(k)
                            Next k
                            Print #mLog, "FIXED," & i & "," & g - mFirst(i) + 1
                        End If
                    Next g
                ElseIf Not mBent(i) And mFlatName(i) = "" And Not found And Not KnownName(b.Name) Then
                    ' The unfolded body has a new name. A flat plate
                    ' has the same size before and after
                    ok = True
                    For k = 0 To 2
                        If Abs(lo(k) - mLo(i, k)) > 0.001 Or Abs(hi(k) - mHi(i, k)) > 0.001 Then ok = False
                    Next k
                    If ok Then
                        found = True
                        mFlatName(i) = b.Name
                        mFlatCfg(i) = FLAT_CFG & " " & j
                    End If
                End If
            Next i
        Next b
        If Not found Then
            For Each b In mPart.GetBodies2(0, False)
                BodyBox b, lo, hi
                Print #mLog, "UNKNOWN," & b.Name & "," & N4(lo(0)) & "," & N4(lo(1)) & "," & N4(lo(2)) & "," & _
                    N4(hi(0)) & "," & N4(hi(1)) & "," & N4(hi(2))
            Next b
            Unfold = flats(j) & " is not as long as calculated"
            Exit Function
        End If
        ' Only this piece stays in its configuration, so that
        ' its views and files can not show anything else
        For i = 1 To mN
            If mFlatCfg(i) = FLAT_CFG & " " & j Then
                For k = 1 To mN
                    If k <> i Then ok = mPart.FeatureByName(mFeat(k)).SetSuppression2(0, 1, Nothing)
                Next k
                ' That folds it again, so it is unfolded once more
                ok = mPart.FeatureByName(flats(j)).SetSuppression2(1, 1, Nothing)
                mPart.ForceRebuild3 False
                HideSketches mPart.FeatureByName(flats(j))
                Set mBody(i) = Nothing
                FindBodies i
                If mBody(i) Is Nothing Or UBound(mPart.GetBodies2(0, False)) <> 0 Then
                    Unfold = "the flat pattern of plate " & i & " does not stand alone"
                    Exit Function
                End If
            End If
        Next i
    Next j
    For i = 1 To mN
        If mFlatName(i) = "" Then
            Unfold = "plate " & i & " has no flat pattern"
            Exit Function
        End If
    Next i
    mPart.ShowConfiguration2 mCfg
    For j = 1 To n
        HideSketches mPart.FeatureByName(flats(j))
    Next j
    For h = 1 To mHoles
        If mBent(mHPlate(h)) Then
            For k = 0 To 2
                lo(k) = mHAt(h, k)
            Next k
            OnFlat mHLeg(h), lo
            For k = 0 To 2
                mHFlat(h, k) = lo(k)
            Next k
        End If
    Next h
    ShowState 0
End Function

Private Function KnownName(ByVal nm As String) As Boolean
    Dim i As Long

    For i = 1 To mN
        If mBodyName(i) = nm Then KnownName = True
    Next i
End Function

' Bend lines and bounding box would show in every view
Private Sub HideSketches(ByVal ft As Object)
    Dim sb As Object

    Set sb = ft.GetFirstSubFeature
    Do While Not sb Is Nothing
        If sb.GetTypeName2 = "ProfileFeature" Then
            mPart.ClearSelection2 True
            sb.Select2 False, 0
            mPart.BlankSketch
        End If
        Set sb = sb.GetNextSubFeature
    Loop
    mPart.ClearSelection2 True
End Sub

Private Sub KeepFlat(ByRef list() As String, ByRef n As Long, ByVal nm As String)
    Dim i As Long

    For i = 1 To n
        If list(i) = nm Then Exit Sub
    Next i
    n = n + 1
    list(n) = nm
End Sub

' The flat piece if leg g stays in its place
Private Sub FlatBox(ByVal i As Long, ByVal g As Long, ByRef lo() As Double, ByRef hi() As Double)
    Dim k As Long
    Dim a As Double
    Dim b As Double

    For k = 0 To 2
        lo(k) = mLLo(g, k)
        hi(k) = mLHi(g, k)
    Next k
    a = FlatPlace(g, 0#)
    b = FlatPlace(g, mDevLen(i))
    lo(mLAlong(g)) = IIf(a < b, a, b)
    hi(mLAlong(g)) = IIf(a < b, b, a)
End Sub

Private Function LegStart(ByVal g As Long) As Double
    LegStart = IIf(mLSign(g) > 0, mLLo(g, mLAlong(g)), mLHi(g, mLAlong(g)))
End Function

' Developed length -> place along the leg that stays
Private Function FlatPlace(ByVal g As Long, ByVal dev As Double) As Double
    FlatPlace = LegStart(g) + mLSign(g) * (dev - mLDev(g))
End Function

' A point of a folded leg -> its place in the flat piece
Private Sub OnFlat(ByVal g As Long, ByRef p() As Double)
    Dim f As Long
    Dim q As Double

    f = mFixed(mLP(g))
    If f = g Then Exit Sub
    q = FlatPlace(f, mLDev(g) + mLSign(g) * (p(mLAlong(g)) - LegStart(g)))
    p(mLAx(f)) = IIf(mLT(f) > 0, mLLo(f, mLAx(f)), mLHi(f, mLAx(f)))
    p(mLAlong(f)) = q
End Sub

' The welded assembly (0) or the configuration in which
' piece i is flat, with fresh body pointers
Private Sub ShowState(ByVal i As Long)
    If mCfg = "" Then Exit Sub
    If i > 0 Then
        If mFlatCfg(i) = "" Then i = 0
    End If
    If i = 0 Then
        mPart.ShowConfiguration2 mCfg
    Else
        mPart.ShowConfiguration2 mFlatCfg(i)
    End If
    mPart.ForceRebuild3 False
    FindBodies i
End Sub

' True if the bend opens towards the face that is seen
Private Function BendIsUp(ByVal b As Long) As Boolean
    Dim f As Long

    f = mFixed(mBP(b))
    BendIsUp = ((IIf(mSide(mBP(b)) < 0, -1, 1) = -mLT(f)) <> mBOut(b))
End Function

Private Function BendPlace(ByVal b As Long) As Double
    BendPlace = FlatPlace(mFixed(mBP(b)), mBDev(b))
End Function

Private Function Dir1(ByVal ax As Long) As Long
    If ax = 0 Then Dir1 = 1
End Function

Private Function Dir2(ByVal ax As Long) As Long
    Dir2 = IIf(ax = 2, 1, 2)
End Function

' Model point in inches -> sketch point in metres
Private Function InSketch(ByVal sk As Object, ByRef p() As Double) As Variant
    Dim a(0 To 2) As Double
    Dim w As Variant
    Dim pt As Object
    Dim k As Long

    For k = 0 To 2
        a(k) = p(k) * M
    Next k
    w = a
    Set pt = mApp.GetMathUtility.CreatePoint((w))
    Set pt = pt.MultiplyTransform(sk.ModelToSketchTransform)
    InSketch = pt.ArrayData
End Function

' ==========================================
' MEASURE: which body is which plate
' ==========================================
Private Function MeasurePlates() As String
    Dim vBodies As Variant
    Dim b As Variant
    Dim fc As Variant
    Dim sr As Variant
    Dim lo(0 To 2) As Double
    Dim hi(0 To 2) As Double
    Dim i As Long
    Dim k As Long
    Dim n As Long
    Dim h As Long
    Dim axis As Long
    Dim ok As Boolean

    vBodies = mPart.GetBodies2(0, False)
    If Not IsArray(vBodies) Then
        MeasurePlates = "no bodies"
        Exit Function
    End If
    If UBound(vBodies) + 1 <> mN Then
        MeasurePlates = UBound(vBodies) + 1 & " bodies instead of " & mN
        Exit Function
    End If
    For Each b In vBodies
        BodyBox b, lo, hi
        n = 0
        For i = 1 To mN
            ok = True
            For k = 0 To 2
                If mBent(i) Then
                    If Abs(lo(k) - mFoLo(i, k)) > 0.001 Or Abs(hi(k) - mFoHi(i, k)) > 0.001 Then ok = False
                ElseIf Abs(lo(k) - mLo(i, k)) > 0.001 Or Abs(hi(k) - mHi(i, k)) > 0.001 Then
                    ok = False
                End If
            Next k
            If ok And mBent(i) Then ok = BendsFit(b, i, False)
            If ok Then n = i
        Next i
        If n = 0 Then
            MeasurePlates = "body " & b.Name & " is not in the form: " & N4(lo(0)) & " " & N4(lo(1)) & " " & N4(lo(2))
            Exit Function
        End If
        If mBodyName(n) <> "" Then
            MeasurePlates = "two bodies for plate " & n
            Exit Function
        End If
        Set mBody(n) = b
        mBodyName(n) = b.Name
        mVol(n) = b.GetMassProperties(1#)(3) / M ^ 3
        If mBent(n) Then
            Print #mLog, "FOLDED," & n & "," & N4(lo(0)) & "," & N4(lo(1)) & "," & N4(lo(2)) & "," & _
                N4(hi(0)) & "," & N4(hi(1)) & "," & N4(hi(2))
            ok = BendsFit(b, n, True)
        Else
            For k = 0 To 2
                mLo(n, k) = lo(k)
                mHi(n, k) = hi(k)
                mLLo(mFirst(n), k) = lo(k)
                mLHi(mFirst(n), k) = hi(k)
            Next k
        End If
        ' Holes: the other cylinders of the finished body
        For Each fc In b.GetFaces
            If fc.GetSurface.IsCylinder Then
                sr = fc.GetSurface.CylinderParams
                axis = 0
                For k = 1 To 2
                    If Abs(sr(3 + k)) > Abs(sr(3 + axis)) Then axis = k
                Next k
                If Not (mBent(n) And axis = mRun(n)) Then
                    h = h + 1
                    Print #mLog, "HOLE," & n & "," & N4(sr(0) / M) & "," & N4(sr(1) / M) & "," & _
                        N4(sr(2) / M) & "," & N4(sr(6) * 2# / M) & "," & axis
                End If
            End If
        Next fc
    Next b
    If h <> mHoles Then MeasurePlates = h & " holes instead of " & mHoles
End Function

' Body pointers are lost after a rebuild. The names stay
Private Sub FindBodies(Optional ByVal flat As Long = 0)
    Dim lo(0 To 2) As Double
    Dim hi(0 To 2) As Double
    Dim k As Long
    Dim hit As Boolean
    Dim b As Variant
    Dim i As Long

    For Each b In mPart.GetBodies2(0, False)
        For i = 1 To mN
            If i = flat Then
                ' By its size: SOLIDWORKS renames an unfolded body
                BodyBox b, lo, hi
                hit = True
                For k = 0 To 2
                    If Abs(lo(k) - mLo(i, k)) > 0.001 Or Abs(hi(k) - mHi(i, k)) > 0.001 Then hit = False
                Next k
                If hit Then
                    Set mBody(i) = b
                    mFlatName(i) = b.Name
                End If
            ElseIf mBodyName(i) = b.Name Then
                Set mBody(i) = b
            End If
        Next i
    Next b
End Sub

Private Function N4(ByVal x As Double) As String
    N4 = Replace(Format$(x, "0.0000"), ",", ".")
End Function

' ==========================================
' FIT: no plate inside another one, and every
' plate must touch the rest of the assembly
' ==========================================
Private Function CheckTouch() As String
    Dim a As Long
    Dim b As Long
    Dim k As Long
    Dim h As Long
    Dim flat As Long
    Dim gap As Long
    Dim over As Double
    Dim joined(1 To 60) As Boolean
    Dim lo(0 To 2) As Double
    Dim hi(0 To 2) As Double
    Dim grew As Boolean
    Dim hit As Boolean
    Dim t As Long
    Dim s As Long
    Dim c As Long

    For h = 1 To mHoles
        a = mHLeg(h)
        For k = 0 To 2
            If k <> mLAx(a) Then
                If mHAt(h, k) - mHDia(h) / 2# <= mLLo(a, k) Or _
                    mHAt(h, k) + mHDia(h) / 2# >= mLHi(a, k) Then
                    CheckTouch = "hole " & h & " is not inside plate " & mLP(a) & _
                        IIf(mBent(mLP(a)), " or touches a bend", "")
                    Exit Function
                End If
            End If
        Next k
        For c = 0 To 3
            t = Dir1(mLAx(a))
            s = Dir2(mLAx(a))
            If mClip(mLP(a), c) > 0# And Not mBent(mLP(a)) Then
                over = IIf(c = 1 Or c = 2, mLHi(a, t) - mHAt(h, t), mHAt(h, t) - mLLo(a, t)) + _
                    IIf(c >= 2, mLHi(a, s) - mHAt(h, s), mHAt(h, s) - mLLo(a, s))
                If (over - mClip(mLP(a), c)) / Sqr(2#) <= mHDia(h) / 2# Then
                    CheckTouch = "hole " & h & " is not inside plate " & mLP(a)
                    Exit Function
                End If
            End If
        Next c
    Next h
    For b = 1 To mBends
        For a = 1 To mLegs
            For k = 0 To 2
                lo(k) = mLLo(a, k)
                hi(k) = mLHi(a, k)
            Next k
            If mLP(a) <> mBP(b) Then
                hit = InBend(b, lo, hi)
                If hit And HasClips(mLP(a)) And mLAx(a) = mRun(mBP(b)) Then hit = CutInBend(b, mLP(a))
                If hit Then
                    CheckTouch = "plate " & mBP(b) & " and plate " & mLP(a) & " run into each other"
                    Exit Function
                End If
            End If
        Next a
        For a = 1 To mBends
            For k = 0 To 2
                lo(k) = BendSquare(a, k, False)
                hi(k) = BendSquare(a, k, True)
            Next k
            If mBP(a) <> mBP(b) Then
                If InBend(b, lo, hi) Then
                    CheckTouch = "plate " & mBP(b) & " and plate " & mBP(a) & " run into each other"
                    Exit Function
                End If
            End If
        Next a
    Next b
    joined(1) = True
    Do
        grew = False
        For a = 1 To mLegs
            For b = 1 To mLegs
                If mLP(a) <> mLP(b) Then
                    flat = 0
                    gap = 0
                    For k = 0 To 2
                        over = Overlap(a, b, k)
                        If Abs(over) <= TOL Then
                            flat = flat + 1
                        ElseIf over < 0# Then
                            gap = gap + 1
                        End If
                    Next k
                    If gap = 0 And flat = 0 Then
                        CheckTouch = "plate " & mLP(a) & " and plate " & mLP(b) & " run into each other"
                        Exit Function
                    End If
                    If gap = 0 And flat = 1 And joined(mLP(a)) And Not joined(mLP(b)) And Joint(a, b, t, s) Then
                        joined(mLP(b)) = True
                        grew = True
                    End If
                End If
            Next b
        Next a
    Loop While grew
    For a = 1 To mN
        If Not joined(a) Then CheckTouch = CheckTouch & " " & a
    Next a
    If CheckTouch <> "" Then CheckTouch = "these plates do not touch the others:" & CheckTouch
End Function

Private Function Overlap(ByVal a As Long, ByVal b As Long, ByVal k As Long) As Double
    Overlap = IIf(mLHi(a, k) < mLHi(b, k), mLHi(a, k), mLHi(b, k)) - _
        IIf(mLLo(a, k) > mLLo(b, k), mLLo(a, k), mLLo(b, k))
End Function

' ==========================================
' ETCHED LINES, from the measured bodies
' ==========================================
Private Sub FindEtch()
    Dim a As Long
    Dim b As Long
    Dim t As Long
    Dim faceA(1 To 60) As Long
    Dim faceB(1 To 60) As Long
    Dim pass As Long
    Dim s As Long

    ' First pass counts the parts on both faces, second pass draws
    For pass = 1 To 2
        For a = 1 To mLegs - 1
            For b = a + 1 To mLegs
                If Joint(a, b, t, s) Then
                    If pass = 1 Then
                        If t = mLAx(a) Then If s = -mLT(a) Then faceA(mLP(a)) = faceA(mLP(a)) + 1 Else faceB(mLP(a)) = faceB(mLP(a)) + 1
                        If t = mLAx(b) Then If -s = -mLT(b) Then faceA(mLP(b)) = faceA(mLP(b)) + 1 Else faceB(mLP(b)) = faceB(mLP(b)) + 1
                    ElseIf mAskLines Then
                        If t = mLAx(a) Then If s * mLT(a) = mSide(mLP(a)) * mLT(mFixed(mLP(a))) Then EdgesOf a, b, s
                        If t = mLAx(b) Then If -s * mLT(b) = mSide(mLP(b)) * mLT(mFixed(mLP(b))) Then EdgesOf b, a, -s
                    End If
                End If
            Next b
        Next a
        If pass = 1 Then
            For a = 1 To mN
                mSide(a) = 0
                If faceA(a) + faceB(a) > 0 And mAskLines Then
                    mSide(a) = IIf(faceA(a) >= faceB(a), -mLT(mFixed(a)), mLT(mFixed(a)))
                End If
            Next a
        End If
    Next pass
    If mAskBend Then MarkBends
    If mAskMarks Then FindMarks
End Sub

' Short marks at both ends of every bend that reads UP
Private Sub MarkBends()
    Dim b As Long
    Dim i As Long
    Dim n As Long
    Dim c As Long
    Dim size As Double
    Dim q As Double
    Dim at As Double

    For b = 1 To mBends
        If BendIsUp(b) Then
            i = mBP(b)
            size = mHi(i, mRun(i)) - mLo(i, mRun(i))
            n = 0
            If size >= 2# * mMargin + BEND_MARK - 0.000001 Then n = 1
            If size > 2# * (mMargin + BEND_MARK) Then n = 2
            at = BendPlace(b)
            For c = 1 To n
                q = mLo(i, mRun(i)) + mMargin
                If n = 1 Then q = mLo(i, mRun(i)) + (size - BEND_MARK) / 2#
                If c = 2 Then q = mHi(i, mRun(i)) - mMargin - BEND_MARK
                If mRun(i) = Dir1(mAx(i)) Then
                    FlatLine i, q, at, q + BEND_MARK, at
                Else
                    FlatLine i, at, q, at, q + BEND_MARK
                End If
            Next c
        End If
    Next b
End Sub

' Edges of leg b on the broad face of leg a
Private Sub EdgesOf(ByVal a As Long, ByVal b As Long, ByVal side As Long)
    Dim u As Long
    Dim v As Long
    Dim bx(0 To 3) As Double
    Dim i As Long

    u = Dir1(mLAx(a))
    v = Dir2(mLAx(a))
    bx(0) = JointEnd(a, b, u, False, mLAx(a), side)
    bx(1) = JointEnd(a, b, v, False, mLAx(a), side)
    bx(2) = JointEnd(a, b, u, True, mLAx(a), side)
    bx(3) = JointEnd(a, b, v, True, mLAx(a), side)
    For i = 0 To 2 Step 2
        ' Where the other piece starts to bend there is no edge
        If Not Soft(b, u, bx(i)) Then OneLine a, 1, bx(i), bx(1), bx(3)
        If Not Soft(b, v, bx(i + 1)) Then OneLine a, 0, bx(i + 1), bx(0), bx(2)
    Next i
End Sub

Private Function Soft(ByVal b As Long, ByVal k As Long, ByVal x As Double) As Boolean
    If mLAlong(b) <> k Then Exit Function
    Soft = (Abs(mLSoft(b, 0) - x) < TOL Or Abs(mLSoft(b, 1) - x) < TOL)
End Function

Private Sub OneLine(ByVal a As Long, ByVal along As Long, _
    ByVal fixed As Double, ByVal s0 As Double, ByVal e0 As Double)

    Dim run As Long
    Dim acr As Long
    Dim s(1 To 60) As Double
    Dim e(1 To 60) As Double
    Dim n As Long
    Dim h As Long
    Dim i As Long
    Dim last As Long
    Dim reach As Double
    Dim half As Double

    run = IIf(along = 1, Dir2(mLAx(a)), Dir1(mLAx(a)))
    acr = IIf(along = 1, Dir1(mLAx(a)), Dir2(mLAx(a)))
    If fixed - mLLo(a, acr) < TOL Or mLHi(a, acr) - fixed < TOL Then Exit Sub
    n = 1
    s(1) = LineEnd(a, run, False, acr, fixed) + mMargin
    e(1) = LineEnd(a, run, True, acr, fixed) - mMargin
    If s0 > s(1) Then s(1) = s0
    If e0 < e(1) Then e(1) = e0
    For h = 1 To mHoles
        If mHLeg(h) = a Then
            reach = mHDia(h) / 2# + mMargin
            If Abs(mHAt(h, acr) - fixed) < reach Then
                half = Sqr(reach ^ 2 - (mHAt(h, acr) - fixed) ^ 2)
                last = n
                For i = 1 To last
                    If mHAt(h, run) + half < e(i) And mHAt(h, run) - half > s(i) Then
                        n = n + 1
                        s(n) = mHAt(h, run) + half
                        e(n) = e(i)
                        e(i) = mHAt(h, run) - half
                    ElseIf mHAt(h, run) + half >= e(i) And mHAt(h, run) - half < e(i) Then
                        e(i) = mHAt(h, run) - half
                    ElseIf mHAt(h, run) - half <= s(i) And mHAt(h, run) + half > s(i) Then
                        s(i) = mHAt(h, run) + half
                    End If
                Next i
            End If
        End If
    Next h
    For i = 1 To n
        If e(i) - s(i) >= mMargin Then
            If along = 1 Then
                KeepLine a, fixed, s(i), fixed, e(i)
            Else
                KeepLine a, s(i), fixed, e(i), fixed
            End If
        End If
    Next i
End Sub

' A line on a leg, kept in the directions of the flat piece
Private Sub KeepLine(ByVal a As Long, ByVal u1 As Double, ByVal v1 As Double, _
    ByVal u2 As Double, ByVal v2 As Double)

    Dim p(0 To 2) As Double
    Dim q(0 To 2) As Double
    Dim i As Long

    i = mLP(a)
    p(mLAx(a)) = 0#
    p(Dir1(mLAx(a))) = u1
    p(Dir2(mLAx(a))) = v1
    q(mLAx(a)) = 0#
    q(Dir1(mLAx(a))) = u2
    q(Dir2(mLAx(a))) = v2
    If mBent(i) Then
        OnFlat a, p
        OnFlat a, q
    End If
    FlatLine i, p(Dir1(mAx(i))), p(Dir2(mAx(i))), q(Dir1(mAx(i))), q(Dir2(mAx(i)))
End Sub

Private Sub FlatLine(ByVal a As Long, ByVal u1 As Double, ByVal v1 As Double, _
    ByVal u2 As Double, ByVal v2 As Double)

    Dim i As Long

    For i = 1 To mLines
        If mEPlate(i) = a Then
            If Abs(mEAt(i, 0) - u1) + Abs(mEAt(i, 1) - v1) + _
                Abs(mEAt(i, 2) - u2) + Abs(mEAt(i, 3) - v2) < TOL Then Exit Sub
            If Abs(mEAt(i, 0) - u2) + Abs(mEAt(i, 1) - v2) + _
                Abs(mEAt(i, 2) - u1) + Abs(mEAt(i, 3) - v1) < TOL Then Exit Sub
        End If
    Next i
    mLines = mLines + 1
    mEPlate(mLines) = a
    mEAt(mLines, 0) = u1
    mEAt(mLines, 1) = v1
    mEAt(mLines, 2) = u2
    mEAt(mLines, 3) = v2
End Sub

' The same letters on both sides of a joint in one plane
Private Sub FindMarks()
    Dim a As Long
    Dim b As Long
    Dim t As Long
    Dim n As Long
    Dim c As Long
    Dim i As Long
    Dim j As Long
    Dim jA(1 To 100) As Long
    Dim jB(1 To 100) As Long
    Dim jK(1 To 100) As Long
    Dim jSort(1 To 100) As Double
    Dim best As Long
    Dim o As Long
    Dim middle As Double
    Dim s As Long

    For a = 1 To mLegs - 1
        For b = a + 1 To mLegs
            If mLAx(a) = mLAx(b) And mLP(a) <> mLP(b) Then
                If Joint(a, b, t, s) Then n = 1 Else n = 0
                If n = 1 And t <> mLAx(a) Then
                    ' Bent pieces end to end touch with every leg:
                    ' one mark, on the leg with the widest joint
                    o = 3 - t - mLAx(a)
                    j = 0
                    For i = 1 To c
                        If mLP(jA(i)) = mLP(a) And mLP(jB(i)) = mLP(b) And jK(i) = t Then j = i
                    Next i
                    If j > 0 Then
                        If Overlap(a, b, o) <= Overlap(jA(j), jB(j), 3 - t - mLAx(jA(j))) + TOL Then GoTo NextPair
                    Else
                        c = c + 1
                        j = c
                    End If
                    jA(j) = a
                    jB(j) = b
                    jK(j) = t
                    ' Sort: plane, height of the plane, direction, place
                    jSort(j) = mLAx(a) * 1000000000# + Int((mLLo(a, mLAx(a)) + 5000#) * 100#) * 1000# + _
                        t * 100# + (IIf(mLLo(a, t) > mLLo(b, t), mLLo(a, t), mLLo(b, t)) + 5000#) / 100#
                End If
            End If
NextPair:
        Next b
    Next a
    For i = 1 To c
        best = 0
        For j = 1 To c
            If jA(j) > 0 Then
                If best = 0 Then
                    best = j
                ElseIf jSort(j) < jSort(best) Then
                    best = j
                End If
            End If
        Next j
        a = jA(best)
        b = jB(best)
        t = jK(best)
        o = 3 - t - mLAx(a)
        s = IIf(Abs(mLHi(a, t) - mLLo(b, t)) <= TOL, 1, -1)
        middle = (JointEnd(a, b, o, False, t, s) + JointEnd(a, b, o, True, t, s)) / 2#
        KeepMark a, Letters(i - 1), t, s, middle
        KeepMark b, Letters(i - 1), t, -s, middle
        jA(best) = 0
    Next i
End Sub

Private Sub KeepMark(ByVal a As Long, ByVal text As String, ByVal t As Long, _
    ByVal s As Long, ByVal middle As Double)

    Dim p(0 To 2) As Double
    Dim i As Long

    i = mLP(a)
    p(3 - t - mLAx(a)) = middle
    p(t) = IIf(s > 0, mLHi(a, t) - 1.25, mLLo(a, t) + 1.25)
    If mBent(i) Then OnFlat a, p
    mMarks = mMarks + 1
    mTPlate(mMarks) = i
    mTText(mMarks) = text
    mTAt(mMarks, 0) = p(Dir1(mAx(i)))
    mTAt(mMarks, 1) = p(Dir2(mAx(i)))
End Sub

' AA, BB ... ZZ, then AB, AC ... without I and O
Private Function Letters(ByVal n As Long) As String
    Const ABC As String = "ABCDEFGHJKLMNPQRSTUVWXYZ"
    Dim i As Long
    Dim j As Long

    If n < 24 Then
        Letters = String$(2, Mid$(ABC, n + 1, 1))
        Exit Function
    End If
    n = n - 24
    For i = 1 To 23
        For j = i + 1 To 24
            If n = 0 Then
                Letters = Mid$(ABC, i, 1) & Mid$(ABC, j, 1)
                Exit Function
            End If
            n = n - 1
        Next j
    Next i
End Function

' ==========================================
' CUT LIST: SOLIDWORKS groups equal bodies,
' the macro numbers and names the groups
' ==========================================
Private Function NameItems() As String
    Dim ft As Object
    Dim sb As Object
    Dim bf As Object
    Dim cp As Object
    Dim b As Variant
    Dim i As Long
    Dim k As Long
    Dim first As Long
    Dim n As Long
    Dim next_ As Long
    Dim group(1 To 60) As Object
    Dim t As Double
    Dim marked As Boolean

    FindBodies
    Set ft = mPart.FirstFeature
    Do While Not ft Is Nothing
        If ft.GetTypeName2 = "SolidBodyFolder" Then
            ft.GetSpecificFeature2.SetAutomaticCutList True
            ft.GetSpecificFeature2.SetAutomaticUpdate True
            ft.GetSpecificFeature2.UpdateCutList
            Set sb = ft.GetFirstSubFeature
            Do While Not sb Is Nothing
                If sb.GetTypeName2 = "CutListFolder" Then
                    Set bf = sb.GetSpecificFeature2
                    If bf.GetBodyCount > 0 Then
                        first = 99
                        For Each b In bf.GetBodies
                            For i = 1 To mN
                                If mBodyName(i) = b.Name Then
                                    If i < first Then first = i
                                End If
                            Next i
                        Next b
                        If first = 99 Then
                            NameItems = "a cut list item has an unknown body"
                            Exit Function
                        End If
                        Set group(first) = sb
                    End If
                End If
                Set sb = sb.GetNextSubFeature
            Loop
        End If
        Set ft = ft.GetNextFeature
    Loop

    For first = 1 To mN
        If Not group(first) Is Nothing Then
            next_ = next_ + 1
            Set bf = group(first).GetSpecificFeature2
            n = bf.GetBodyCount
            marked = False
            For i = 1 To mN
                For Each b In bf.GetBodies
                    If mBodyName(i) = b.Name Then
                        mItem(i) = next_
                        mCount(i) = n
                        mName(i) = mPartId & "-" & next_
                        For k = 1 To mMarks
                            If mTPlate(k) = i Then marked = True
                        Next k
                        If mDesc(i) <> mDesc(first) Then
                            NameItems = "item " & next_ & " has different descriptions"
                            Exit Function
                        End If
                    End If
                Next b
            Next i
            k = 0
            For i = 1 To mN
                If mItem(i) = next_ Then
                    k = k + 1
                    mSuffix(i) = ""
                    If marked And n > 1 Then mSuffix(i) = "_" & k
                    mShown(i) = (mSuffix(i) <> "" Or k = 1)
                End If
            Next i
            t = mT(first)
            Set cp = group(first).CustomPropertyManager
            NameItems = NameItems & WriteProp(cp, "NAME", mPartId & "-" & next_)
            ' SOLIDWORKS keeps Description of sheet metal for itself
            ' and refuses to write it (code 1), so PIECE is used
            NameItems = NameItems & WriteProp(cp, "PIECE", mDesc(first))
            NameItems = NameItems & WriteProp(cp, "PROFILE", Fraction(t) & """ PLATE")
            NameItems = NameItems & WriteProp(cp, "TOTAL", n & "*" & mQty & " =" & n * mQty)
            NameItems = NameItems & WriteProp(cp, "METHOD", IIf(mMethod(first) = "", "-", mMethod(first)))
            If NameItems <> "" Then
                NameItems = "item " & next_ & ":" & NameItems
                Exit Function
            End If
        End If
    Next first
    For i = 1 To mN
        If mItem(i) = 0 Then
            NameItems = "plate " & i & " is in no cut list item"
            Exit Function
        End If
        Print #mLog, "PLATE," & i & "," & mItem(i) & "," & mName(i) & mSuffix(i) & "," & mAx(i) & "," & _
            mSide(i) & "," & N4(mLo(i, 0)) & "," & N4(mLo(i, 1)) & "," & N4(mLo(i, 2)) & "," & _
            N4(mHi(i, 0)) & "," & N4(mHi(i, 1)) & "," & N4(mHi(i, 2)) & "," & _
            N4(mVol(i))
    Next i
    Set cp = mPart.Extension.CustomPropertyManager("")
    NameItems = NameItems & WriteProp(cp, "MATERIAL NAME", mMaterial)
    NameItems = NameItems & WriteProp(cp, "ASSEMBLY", mPartId)
    NameItems = NameItems & WriteProp(cp, "ASSEMBLY QTY", CStr(mQty))
End Function

' SOLIDWORKS answers with a number when it refuses a property.
' Without this the drawing would show an old or empty text
Private Function WriteProp(ByVal cp As Object, ByVal nm As String, ByVal text As String) As String
    Dim code As Long

    code = cp.Add3(nm, 30, text, 2)
    If code <> 0 Then WriteProp = " " & nm & " was not written, code " & code
End Function

' The value as the drawing shows it, "" if there is none
Private Function ReadProp(ByVal cp As Object, ByVal nm As String) As String
    Dim raw As String
    Dim shown As String
    Dim solved As Boolean

    If cp.Get5(nm, False, raw, shown, solved) = 1 Then Exit Function
    ReadProp = shown
End Function

Private Function Differs(ByVal cp As Object, ByVal nm As String, ByVal text As String) As String
    Dim found As String

    found = ReadProp(cp, nm)
    If found <> text Then Differs = " " & nm & " is '" & found & "' and not '" & text & "'"
End Function

' The cut list item of plate i, found again each time
Private Function ItemOf(ByVal i As Long) As Object
    Dim ft As Object
    Dim sb As Object
    Dim b As Variant

    Set ft = mPart.FirstFeature
    Do While Not ft Is Nothing
        If ft.GetTypeName2 = "SolidBodyFolder" Then
            Set sb = ft.GetFirstSubFeature
            Do While Not sb Is Nothing
                If sb.GetTypeName2 = "CutListFolder" Then
                    If sb.GetSpecificFeature2.GetBodyCount > 0 Then
                        For Each b In sb.GetSpecificFeature2.GetBodies
                            If b.Name = mBodyName(i) Then Set ItemOf = sb
                        Next b
                    End If
                End If
                Set sb = sb.GetNextSubFeature
            Loop
        End If
        Set ft = ft.GetNextFeature
    Loop
End Function

' After the last rebuild and before anything is saved: read
' every property back, and compare the flat size that
' SOLIDWORKS writes into the cut list with the measured one.
' That size is zero when a flat pattern failed
Private Function CheckItems() As String
    Dim cp As Object
    Dim it As Object
    Dim i As Long
    Dim d As Double
    Dim bad As String

    mPart.ForceRebuild3 False
    For i = 1 To mN
        Set it = ItemOf(i)
        If it Is Nothing Then
            CheckItems = "plate " & i & " is in no cut list item"
            Exit Function
        End If
        Set cp = it.CustomPropertyManager
        d = mCount(i)
        bad = Differs(cp, "NAME", mName(i)) & _
            Differs(cp, "PIECE", mDesc(i)) & _
            Differs(cp, "PROFILE", Fraction(mT(i)) & """ PLATE") & _
            Differs(cp, "TOTAL", d & "*" & mQty & " =" & d * mQty) & _
            Differs(cp, "METHOD", IIf(mMethod(i) = "", "-", mMethod(i)))
        bad = bad & FlatSize(cp, i)
        If bad <> "" Then
            CheckItems = "item " & mItem(i) & ":" & bad
            Exit Function
        End If
    Next i
    Set cp = mPart.Extension.CustomPropertyManager("")
    CheckItems = Differs(cp, "MATERIAL NAME", mMaterial) & _
        Differs(cp, "ASSEMBLY", mPartId) & Differs(cp, "ASSEMBLY QTY", CStr(mQty))
    If CheckItems = "" Then Print #mLog, "READBACK," & mN
End Function

Private Function FlatSize(ByVal cp As Object, ByVal i As Long) As String
    Dim a As Double
    Dim b As Double
    Dim x As Double
    Dim y As Double
    Dim d As Double

    a = Val(Replace(ReadProp(cp, "Bounding Box Length"), ",", "."))
    b = Val(Replace(ReadProp(cp, "Bounding Box Width"), ",", "."))
    x = mHi(i, Dir1(mAx(i))) - mLo(i, Dir1(mAx(i)))
    y = mHi(i, Dir2(mAx(i))) - mLo(i, Dir2(mAx(i)))
    If a < b Then
        d = a
        a = b
        b = d
    End If
    If x < y Then
        d = x
        x = y
        y = d
    End If
    Print #mLog, "FLATSIZE," & i & "," & N4(a) & "," & N4(b) & "," & N4(x) & "," & N4(y)
    If a <= 0# Or b <= 0# Then
        FlatSize = " flat size is zero, the flat pattern failed"
    ElseIf HasClips(i) Then
        ' With cut corners the smallest box can be turned
        If a * b > x * y + 0.2 Then FlatSize = " flat size " & N4(a) & " x " & N4(b) & " is too large"
    ElseIf Abs(a - x) > 0.01 Or Abs(b - y) > 0.01 Then
        FlatSize = " flat size is " & N4(a) & " x " & N4(b) & " and not " & N4(x) & " x " & N4(y)
    End If
End Function

Private Sub InjectFault()
    Dim cp As Object
    Dim i As Long

    For i = 1 To mN
        If mBent(i) Then Exit For
    Next i
    Set cp = ItemOf(i).CustomPropertyManager
    Select Case mFault
        Case 1
            cp.Add3 "TOTAL", 30, "9*9 =81", 2
        Case 2
            cp.Delete2 "PROFILE"
        Case 3
            mPart.Extension.CustomPropertyManager("").Add3 "MATERIAL NAME", 30, "304", 2
        Case 5
            mHi(i, mRun(i)) = mHi(i, mRun(i)) + 0.02
        Case 6
            cp.Add3 "NAME", 30, mPartId & "-99", 2
    End Select
End Sub

' A plate that carries other parts moves away from them, so
' that its etched face and the parts on it can be seen
Private Function Explode() As String
    Dim cf As Object
    Dim names As Variant
    Dim sd As Object
    Dim st As Object
    Dim i As Long
    Dim k As Long
    Dim n As Long
    Dim ax As Long
    Dim side As Long
    Dim big As Double
    Dim e As Long

    mExploded = False
    For i = 1 To mN
        mMove(i) = 0#
        n = n + Abs(mSide(i))
        For k = 0 To 2
            If mHi(i, k) - mLo(i, k) > big Then big = mHi(i, k) - mLo(i, k)
        Next k
    Next i
    If n = 0 Then Exit Function

    FindBodies
    Set cf = mPart.ConfigurationManager.ActiveConfiguration
    mPart.CreateExplodedView
    names = mPart.GetExplodedViewNames(cf.Name)
    If Not IsArray(names) Then
        Explode = "no exploded view"
        Exit Function
    End If
    For ax = 0 To 2
        For side = -1 To 1 Step 2
            mPart.ClearSelection2 True
            Set sd = mPart.SelectionManager.CreateSelectData
            sd.Mark = 1
            n = 0
            For i = 1 To mN
                If mAx(i) = ax And mSide(i) = side Then
                    If mBody(i).Select2(True, sd) Then n = n + 1
                    mMove(i) = -side * big * 0.35
                End If
            Next i
            If n > 0 Then
                Set st = Nothing
                Set st = cf.AddPartExplodeStep(names(UBound(names)), _
                    big * 0.35 * M, ax, side > 0, False, e)
                If st Is Nothing Then
                    Explode = "explode step failed (" & e & ")"
                    Exit Function
                End If
                FindBodies
            End If
        Next side
    Next ax
    mPart.ClearSelection2 True
    mPart.ShowExploded False, names(UBound(names))
    mPart.ForceRebuild3 False
    mExploded = True
End Function

Private Function Fraction(ByVal x As Double) As String
    Dim d As Long
    Dim n As Long

    d = 1
    Do While d <= 64
        If Abs(x * d - CLng(x * d)) < 0.0005 Then
            n = CLng(x * d)
            If d = 1 Then
                Fraction = CStr(n)
            Else
                Fraction = Trim$(IIf(n \ d > 0, n \ d & " ", "") & (n Mod d) & "/" & d)
            End If
            Exit Function
        End If
        d = d * 2
    Loop
    Fraction = Format$(x, "0.000")
End Function

Private Function SaveAsNew(ByVal doc As Object, ByVal path As String) As String
    Dim e As Long
    Dim w As Long
    Dim ok As Boolean
    Dim x As Object

    If Dir$(path) <> "" Then
        SaveAsNew = "file exists: " & path
        Exit Function
    End If
    ' All sheets are chosen here. Otherwise SOLIDWORKS can open
    ' a window that asks for them, and the run waits for a click
    If LCase$(Right$(path, 4)) = ".pdf" Then
        Set x = mApp.GetExportFileData(1)
        x.SetSheets 1, Empty
        x.ViewPdfAfterSaving = False
    End If
    ok = doc.Extension.SaveAs(path, 0, 1, x, e, w)
    If Not ok Or e <> 0 Or Dir$(path) = "" Then SaveAsNew = "not saved (" & e & "): " & path
End Function

' ==========================================
' DRAWING
' ==========================================
Private Function BuildDrawing(ByVal basePath As String) As String
    Dim template As String
    Dim ratio As Long
    Dim big As Double
    Dim high As Double
    Dim a As Double
    Dim b As Double
    Dim i As Long
    Dim k As Long
    Dim n As Long
    Dim page As Long
    Dim v As Object
    Dim cx As Double
    Dim cy As Double
    Dim problem As String

    template = mApp.GetUserPreferenceStringValue(10)
    If template = "" Then
        BuildDrawing = "no default drawing template"
        Exit Function
    End If
    For i = 1 To mN
        For k = 0 To 2
            If mHi(i, k) - mLo(i, k) > big Then big = mHi(i, k) - mLo(i, k)
        Next k
        Seen i, mHi(i, Dir1(mAx(i))) - mLo(i, Dir1(mAx(i))), _
            mHi(i, Dir2(mAx(i))) - mLo(i, Dir2(mAx(i))), a, b
        If Abs(b) > high Then high = Abs(b)
    Next i
    ratio = 1
    Do While big / ratio > 6.5 Or high / ratio > 2.2
        ratio = ratio + 1
    Loop

    Set mDraw = mApp.NewDocument(template, 12, SHEET_W * M, SHEET_H * M)
    If mDraw Is Nothing Then
        BuildDrawing = "drawing was not created"
        Exit Function
    End If
    mDraw.SetupSheet5 mDraw.GetCurrentSheet.GetName, 12, 13, 1, ratio, False, "", _
        SHEET_W * M, SHEET_H * M, "", True
    mDraw.GetCurrentSheet.SetName "ASSEMBLY"
    mDraw.GetLayerManager.AddLayer "ETCH", "Etched by the laser", ETCH_COLOR, 0, 2
    mDraw.GetLayerManager.AddLayer "BEND", "Bend lines, not cut and not etched", 0, 4, 0
    mDraw.GetLayerManager.SetCurrentLayer ""

    mStep = "assembly sheet"
    problem = AssemblySheet(basePath & ".SLDPRT", ratio)
    If problem <> "" Then
        BuildDrawing = problem
        Exit Function
    End If

    ' Three pieces on a sheet, each with its information box
    n = 0
    For i = 1 To mN
        If mShown(i) Then
            mStep = "sheet of " & mName(i) & mSuffix(i)
            If n Mod 3 = 0 Then
                page = page + 1
                If Not mDraw.NewSheet4("PLATES " & page, 12, 13, 1, ratio, False, "", _
                    SHEET_W * M, SHEET_H * M, "", 0, 0, 0, 0, 0, 0) Then
                    BuildDrawing = "sheet was not created"
                    Exit Function
                End If
                mDraw.ActivateSheet "PLATES " & page
            End If
            cx = 5#
            cy = 9# - 3.2 * (n Mod 3)
            ShowState i
            Set v = Nothing
            Set v = mDraw.CreateDrawViewFromModelView3(basePath & ".SLDPRT", _
                ViewName(mAx(i), mSide(i)), cx * M, cy * M, 0)
            If v Is Nothing Then
                BuildDrawing = "view was not created"
                Exit Function
            End If
            v.SetName2 "PIECE " & mName(i) & mSuffix(i)
            problem = OneBody(v, i, mFlatCfg(i))
            If problem <> "" Then
                BuildDrawing = mName(i) & mSuffix(i) & ": " & problem
                Exit Function
            End If
            mScale(i) = PieceScale(i)
            v.ScaleRatio = Pair(1, mScale(i))
            v.SetDisplayMode3 False, 2, False, True
            mDraw.ForceRebuild3 False
            CentreView v, i, cx, cy
            problem = PieceView(v, i, cx, cy, mScale(i))
            If problem <> "" Then
                BuildDrawing = mName(i) & mSuffix(i) & ": " & problem
                Exit Function
            End If
            mStep = "side view of " & mName(i) & mSuffix(i)
            problem = FoldedView(basePath & ".SLDPRT", i, 9.6, cy, mScale(i))
            If problem <> "" Then
                BuildDrawing = mName(i) & mSuffix(i) & " side view: " & problem
                Exit Function
            End If
            n = n + 1
        End If
    Next i

    mStep = "save drawing"
    mDraw.ActivateSheet "ASSEMBLY"
    mDraw.ClearSelection2 True
    mDraw.ForceRebuild3 False
    mStep = "read the drawing"
    ReadDrawing
    mStep = "save drawing"
    problem = SaveAsNew(mDraw, basePath & ".SLDDRW")
    If problem = "" Then problem = SaveAsNew(mDraw, basePath & ".pdf")
    BuildDrawing = problem
End Function

' Shows one body of one configuration and checks it: a view
' sometimes keeps the old bodies on the first try
Private Function OneBody(ByVal v As Object, ByVal i As Long, ByVal cfg As String) As String
    Dim one(0 To 0) As Object
    Dim t As Long
    Dim n As Long

    For t = 1 To 4
        If cfg <> "" Then
            ShowState IIf(cfg = mCfg, 0, i)
            v.ReferencedConfiguration = cfg
            mDraw.ForceRebuild3 False
        End If
        If cfg = "" Or cfg = mCfg Then
            FindBodies
            Set one(0) = mBody(i)
            v.Bodies = (one)
            mDraw.ForceRebuild3 False
        End If
        n = ShownBodies(v)
        If n = 1 And (cfg = "" Or v.ReferencedConfiguration = cfg) Then Exit Function
    Next t
    OneBody = n & " bodies in the view, configuration " & v.ReferencedConfiguration & ", wanted " & mBody(i).Name & _
        ", part shows " & mPart.ConfigurationManager.ActiveConfiguration.Name
End Function

Private Function ShownBodies(ByVal v As Object) As Long
    Dim es As Variant
    Dim e As Variant
    Dim known As String

    es = v.GetVisibleEntities2(Nothing, 1)
    If Not IsArray(es) Then Exit Function
    For Each e In es
        If InStr(known, "|" & e.GetBody.Name & "|") = 0 Then
            known = known & "|" & e.GetBody.Name & "|"
            ShownBodies = ShownBodies + 1
        End If
    Next e
End Function

' The finished piece seen along its length, with its two
' outside sizes: for the press brake, or the thickness of a
' flat plate
Private Function FoldedView(ByVal partPath As String, ByVal i As Long, _
    ByVal cx As Double, ByVal cy As Double, ByVal ratio As Long) As String

    Dim v As Object
    Dim r As Long
    Dim p As Variant
    Dim q As Variant
    Dim o As Variant

    ShowState 0
    Set v = mDraw.CreateDrawViewFromModelView3(partPath, ViewName(mRun(i), 1), cx * M, cy * M, 0)
    If v Is Nothing Then
        FoldedView = "view was not created"
        Exit Function
    End If
    FoldedView = OneBody(v, i, mCfg)
    If FoldedView <> "" Then Exit Function
    v.SetName2 IIf(mBent(i), "FOLDED ", "EDGE ") & mName(i) & mSuffix(i)
    r = ratio
    Do
        v.ScaleRatio = Pair(1, r)
        mDraw.ForceRebuild3 False
        p = OnSheet(v, mFoLo(i, 0), mFoLo(i, 1), mFoLo(i, 2))
        q = OnSheet(v, mFoHi(i, 0), mFoHi(i, 1), mFoHi(i, 2))
        If Abs(p(0) - q(0)) <= 1.05 And Abs(p(1) - q(1)) <= 1.8 Then Exit Do
        r = r + 1
    Loop While r < ratio + 60
    v.SetDisplayMode3 False, 2, False, True
    o = v.Position
    v.Position = Pair(o(0) + (cx - (p(0) + q(0)) / 2#) * M, o(1) + (cy - (p(1) + q(1)) / 2#) * M)
    mDraw.ForceRebuild3 False
    FoldedView = Overall(v, cx, cy, Abs(p(0) - q(0)) / 2#, Abs(p(1) - q(1)) / 2#)
    If FoldedView = "" Then FoldedView = InfoBox(v, i, cy)
End Function

' Largest whole scale at which the piece fits its place
Private Function PieceScale(ByVal i As Long) As Long
    Dim a As Double
    Dim b As Double

    Seen i, mHi(i, Dir1(mAx(i))) - mLo(i, Dir1(mAx(i))), _
        mHi(i, Dir2(mAx(i))) - mLo(i, Dir2(mAx(i))), a, b
    PieceScale = 1
    Do While Abs(a) / PieceScale > 6.5 Or Abs(b) / PieceScale > 2.2
        PieceScale = PieceScale + 1
    Loop
End Function

Private Function ViewName(ByVal ax As Long, ByVal side As Long) As String
    ViewName = Array("*Right", "*Top", "*Front")(ax)
    If side < 0 Then ViewName = Array("*Left", "*Bottom", "*Back")(ax)
End Function

' Model point -> right and up, as seen in the view above
Private Sub Seen(ByVal i As Long, ByVal pu As Double, ByVal pv As Double, _
    ByRef a As Double, ByRef b As Double)

    Dim s As Double

    s = IIf(mSide(i) < 0, -1#, 1#)
    Select Case mAx(i)
        Case 0
            a = -s * pv
            b = pu
        Case 1
            a = pu
            b = -s * pv
        Case 2
            a = s * pu
            b = pv
    End Select
End Sub

Private Function Pair(ByVal a As Double, ByVal b As Double) As Variant
    Dim r(0 To 1) As Double

    r(0) = a
    r(1) = b
    Pair = r
End Function

' Model point in inches -> sheet point in inches
Private Function OnSheet(ByVal v As Object, ByVal x As Double, _
    ByVal y As Double, ByVal z As Double) As Variant

    Dim a(0 To 2) As Double
    Dim w As Variant
    Dim pt As Object

    a(0) = x * M
    a(1) = y * M
    a(2) = z * M
    w = a
    Set pt = mApp.GetMathUtility.CreatePoint((w))
    Set pt = pt.MultiplyTransform(v.ModelToViewTransform)
    w = pt.ArrayData
    OnSheet = Pair(w(0) / M, w(1) / M)
End Function

Private Function PlatePoint(ByVal v As Object, ByVal i As Long, _
    ByVal pu As Double, ByVal pv As Double) As Variant

    Dim p(0 To 2) As Double

    p(mAx(i)) = IIf(mSide(i) < 0, mLo(i, mAx(i)), mHi(i, mAx(i)))
    p(Dir1(mAx(i))) = pu
    p(Dir2(mAx(i))) = pv
    PlatePoint = OnSheet(v, p(0), p(1), p(2))
End Function

Private Sub CentreView(ByVal v As Object, ByVal i As Long, _
    ByVal cx As Double, ByVal cy As Double)

    Dim p As Variant
    Dim o As Variant
    Dim u As Long
    Dim w As Long

    u = Dir1(mAx(i))
    w = Dir2(mAx(i))
    p = PlatePoint(v, i, (mLo(i, u) + mHi(i, u)) / 2#, (mLo(i, w) + mHi(i, w)) / 2#)
    o = v.Position
    v.Position = Pair(o(0) + (cx - p(0)) * M, o(1) + (cy - p(1)) * M)
    mDraw.ForceRebuild3 False
End Sub

Private Function AssemblySheet(ByVal partPath As String, ByVal ratio As Long) As String
    Dim v As Object
    Dim w As Object
    Dim r As Long
    Dim q As Long
    Dim k As Long
    Dim items As Long
    Dim isoRatio As Long
    Dim o As Variant
    Dim p As Variant

    Set v = mDraw.CreateDrawViewFromModelView3(partPath, "*Isometric", 5# * M, 6# * M, 0)
    If v Is Nothing Then
        AssemblySheet = "assembly view was not created"
        Exit Function
    End If
    v.SetDisplayMode3 False, 2, False, True
    If mExploded Then
        v.ShowExploded True
        If Not v.IsExploded Then
            AssemblySheet = "the exploded view does not show"
            Exit Function
        End If
    End If
    r = ratio
    Do
        v.ScaleRatio = Pair(1, r)
        mDraw.ForceRebuild3 False
        o = v.GetOutline
        If (o(2) - o(0)) / M < 9.2 And (o(3) - o(1)) / M < 7.2 Then Exit Do
        r = r + 1
    Loop While r < ratio + 60
    isoRatio = r
    p = v.Position
    v.Position = Pair(p(0) + 5.2 * M - (o(0) + o(2)) / 2#, p(1) + 5.7 * M - (o(1) + o(3)) / 2#)
    mDraw.ForceRebuild3 False
    mDraw.ActivateView v.GetName2
    Set w = v.InsertBomTable4(False, 10# * M, 10.5 * M, 1, 1, "", BomTemplate(), False, 0, True)
    If w Is Nothing Then
        AssemblySheet = "parts list was not created"
        Exit Function
    End If
    w.BomFeature.DetailedCutList = True
    w.BomFeature.DissolvePartLevelRows = True
    SetColumn w, 1, "NAME", "NAME"
    SetColumn w, 2, "PIECE", "DESCRIPTION"
    w.SetColumnWidth 0, 0.8 * M, 0
    w.SetColumnWidth 1, 1.8 * M, 0
    w.SetColumnWidth 2, 2.4 * M, 0
    w.SetColumnWidth 3, 0.8 * M, 0

    ' Item number = number in the name
    For k = 1 To mN
        If mItem(k) > items Then items = mItem(k)
    Next k
    For k = 1 To items
        For r = 1 To w.RowCount - 1
            If w.DisplayedText2(r, 1, False) = mPartId & "-" & k Then q = r
        Next r
        If q = 0 Then
            AssemblySheet = "parts list has no " & mPartId & "-" & k
            Exit Function
        End If
        If q <> k Then w.MoveRow q, 3, k - 1
        q = 0
    Next k
    mDraw.ForceRebuild3 False
    AddText mPartId & vbLf & "ASSEMBLIES: " & mQty & vbLf & "MATERIAL: " & mMaterial & vbLf & _
        IIf(mExploded, "EXPLODED VIEW", "ASSEMBLY VIEW") & ", SCALE 1:" & isoRatio & vbLf & _
        "WELD LINES: MAGENTA, ETCHED BY THE LASER", 1#, 1.6, ""
    AssemblySheet = Balloons(v, items)
End Function

Private Function BomTemplate() As String
    BomTemplate = mApp.GetExecutablePath & "\lang\english\bom-standard.sldbomtbt"
    If Dir$(BomTemplate) = "" Then BomTemplate = ""
End Function

Private Sub SetColumn(ByVal w As Object, ByVal c As Long, _
    ByVal prop As String, ByVal title As String)

    w.SetColumnType c, 0
    w.SetColumnCustomProperty c, prop
    w.SetColumnTitle c, title
End Sub

' True when no other part, in its exploded place, stands
' between the edge and the eye of the isometric view. The
' start point p already holds twice the explode distance
Private Function InView(ByVal own As String, ByVal p As Variant, ByVal q As Variant) As Boolean
    Dim g As Long
    Dim i As Long
    Dim k As Long
    Dim s As Long
    Dim w As Double
    Dim a As Double
    Dim b As Double
    Dim c As Double
    Dim near0 As Double
    Dim far0 As Double
    Dim mv As Double

    For i = 1 To mN
        If mBodyName(i) = own Then Exit For
    Next i
    If i > mN Then Exit Function
    own = CStr(i)
    For s = 0 To 4
        w = 0.02 + 0.24 * s
        For g = 1 To mLegs
            i = mLP(g)
            If i <> CLng(own) Then
                near0 = 0.01
                far0 = 1000000#
                For k = 0 To 2
                    c = p(k) / M
                    If k = mAx(CLng(own)) Then c = c - mMove(CLng(own))
                    a = q(k) / M
                    If k = mAx(CLng(own)) Then a = a + mMove(CLng(own))
                    c = c + (a - c) * w
                    mv = 0#
                    If k = mAx(i) Then mv = mMove(i)
                    a = mLLo(g, k) + mv + 0.001 - c
                    b = mLHi(g, k) + mv - 0.001 - c
                    If a > near0 Then near0 = a
                    If b < far0 Then far0 = b
                Next k
                If near0 < far0 Then Exit Function
            End If
        Next g
    Next s
    InView = True
End Function

' Where the arrow of a balloon lands: its lowest point
Private Function TipX(ByVal n As Object, ByVal other As Double) As Double
    Dim z As Variant
    Dim i As Long
    Dim low As Double

    TipX = other
    z = n.GetAnnotation.GetLeaderPointsAtIndex(0)
    If Not IsArray(z) Then Exit Function
    low = 1000000#
    For i = 0 To UBound(z) - 2 Step 3
        If z(i + 1) < low Then
            low = z(i + 1)
            TipX = z(i) / M
        End If
    Next i
End Function

' One linked balloon for every item, in a row above the
' view. The order follows the parts, so no leaders cross
Private Function Balloons(ByVal v As Object, ByVal items As Long) As String
    Dim es As Variant
    Dim e As Variant
    Dim o As Object
    Dim n As Object
    Dim made(1 To 60) As Object
    Dim at(1 To 60) As Double
    Dim used(1 To 60) As Boolean
    Dim yy() As Double
    Dim xx() As Double
    Dim k As Long
    Dim i As Long
    Dim j As Long
    Dim c As Long
    Dim best As Long
    Dim tries As Long
    Dim nm As String
    Dim p As Variant
    Dim q As Variant
    Dim x As Double
    Dim top As Double
    Dim seen As Boolean

    es = v.GetVisibleEntities2(Nothing, 1)
    p = v.GetOutline
    top = p(3) / M + 0.4
    If top > 10.2 Then top = 10.2
    ReDim yy(0 To UBound(es))
    ReDim xx(0 To UBound(es))
    For k = 1 To items
        nm = "|"
        For i = 1 To mN
            If mItem(i) = k Then nm = nm & mBodyName(i) & "|"
        Next i
        For j = 0 To UBound(es)
            yy(j) = -1#
            Set e = es(j)
            If InStr(nm, "|" & e.GetBody.Name & "|") > 0 Then
                If e.GetCurve.IsLine Then
                    p = e.GetStartVertex.GetPoint
                    q = e.GetEndVertex.GetPoint
                    ' The exploded place of the edge
                    For i = 1 To mN
                        If mBodyName(i) = e.GetBody.Name Then
                            p(mAx(i)) = p(mAx(i)) + 2# * mMove(i) * M
                        End If
                    Next i
                    seen = InView(e.GetBody.Name, p, q)
                    p = OnSheet(v, (p(0) + q(0)) / 2# / M, (p(1) + q(1)) / 2# / M, (p(2) + q(2)) / 2# / M)
                    xx(j) = p(0)
                    yy(j) = p(1)
                    ' An edge behind another part only when no other is left
                    If seen Then yy(j) = yy(j) + 100#
                End If
            End If
        Next j
        For tries = 1 To 30
            best = -1
            For j = 0 To UBound(es)
                If yy(j) > 0# Then
                    If best < 0 Then
                        best = j
                    ElseIf yy(j) > yy(best) Then
                        best = j
                    End If
                End If
            Next j
            If best < 0 Then Exit For
            mDraw.ClearSelection2 True
            v.SelectEntity es(best), False
            Set o = mDraw.Extension.CreateBalloonOptions
            o.Style = 1
            o.Size = 2
            o.UpperTextContent = 1
            o.ShowQuantity = True
            o.QuantityPlacement = 1
            o.QuantityDenotationText = "X"
            o.QuantityOverride = False
            Set n = Nothing
            Set n = mDraw.Extension.InsertBOMBalloon2(o)
            yy(best) = -1#
            If Not n Is Nothing Then
                If Val(n.GetBomBalloonText(True)) = k Then
                    Set made(k) = n
                    at(k) = TipX(n, xx(best))
                    Exit For
                End If
                mDraw.ClearSelection2 True
                n.GetAnnotation.Select2 False, 0
                mDraw.EditDelete
            End If
        Next tries
        If made(k) Is Nothing Then
            Balloons = "no balloon for item " & k
            Exit Function
        End If
    Next k
    x = 0.4
    For c = 1 To items
        best = 0
        For k = 1 To items
            If Not used(k) Then
                If best = 0 Then
                    best = k
                ElseIf at(k) < at(best) Then
                    best = k
                End If
            End If
        Next k
        used(best) = True
        If at(best) - 0.2 > x Then x = at(best) - 0.2
        made(best).GetAnnotation.SetPosition2 x * M, top * M, 0#
        x = x + 0.8
    Next c
    mDraw.ClearSelection2 True
End Function

Private Sub AddText(ByVal text As String, ByVal x As Double, ByVal y As Double, _
    ByVal layer As String)

    Dim n As Object

    mDraw.ActivateSheet mDraw.GetCurrentSheet.GetName
    mDraw.ClearSelection2 True
    Set n = mDraw.InsertNote(text)
    If n Is Nothing Then Err.Raise 5, , "note was not created"
    n.GetAnnotation.SetPosition2 x * M, y * M, 0#
    If layer <> "" Then n.GetAnnotation.Layer = layer
    mDraw.ClearSelection2 True
End Sub

' ==========================================
' ONE PIECE: outline sizes, etched lines, box
' ==========================================
Private Function PieceView(ByVal v As Object, ByVal i As Long, _
    ByVal cx As Double, ByVal cy As Double, ByVal ratio As Long) As String

    Dim k As Long
    Dim p As Variant
    Dim q As Variant
    Dim o As Variant
    Dim seg As Object
    Dim h As Double
    Dim halfW As Double
    Dim halfH As Double
    Dim a As Double
    Dim b As Double

    Seen i, mHi(i, Dir1(mAx(i))) - mLo(i, Dir1(mAx(i))), _
        mHi(i, Dir2(mAx(i))) - mLo(i, Dir2(mAx(i))), a, b
    halfW = Abs(a) / 2# / ratio
    halfH = Abs(b) / 2# / ratio

    PieceView = Overall(v, cx, cy, halfW, halfH)
    If PieceView <> "" Then Exit Function

    mDraw.ActivateView v.GetName2
    mDraw.ClearSelection2 True
    o = v.Position
    mDraw.SketchManager.AddToDB = True
    For k = 1 To mLines
        If mEPlate(k) = i Then
            p = PlatePoint(v, i, mEAt(k, 0), mEAt(k, 1))
            q = PlatePoint(v, i, mEAt(k, 2), mEAt(k, 3))
            Set seg = Nothing
            Set seg = mDraw.SketchManager.CreateLine( _
                (p(0) * M - o(0)) * ratio, (p(1) * M - o(1)) * ratio, 0#, _
                (q(0) * M - o(0)) * ratio, (q(1) * M - o(1)) * ratio, 0#)
            If seg Is Nothing Then
                mDraw.SketchManager.AddToDB = False
                PieceView = "an etched line was not drawn"
                Exit Function
            End If
            seg.Layer = "ETCH"
        End If
    Next k
    For k = 1 To mBends
        If mBP(k) = i Then
            If mRun(i) = Dir1(mAx(i)) Then
                p = PlatePoint(v, i, mLo(i, mRun(i)), BendPlace(k))
                q = PlatePoint(v, i, mHi(i, mRun(i)), BendPlace(k))
            Else
                p = PlatePoint(v, i, BendPlace(k), mLo(i, mRun(i)))
                q = PlatePoint(v, i, BendPlace(k), mHi(i, mRun(i)))
            End If
            Set seg = Nothing
            Set seg = mDraw.SketchManager.CreateLine( _
                (p(0) * M - o(0)) * ratio, (p(1) * M - o(1)) * ratio, 0#, _
                (q(0) * M - o(0)) * ratio, (q(1) * M - o(1)) * ratio, 0#)
            If seg Is Nothing Then
                mDraw.SketchManager.AddToDB = False
                PieceView = "a bend line was not drawn"
                Exit Function
            End If
            seg.Layer = "BEND"
        End If
    Next k
    mDraw.SketchManager.AddToDB = False
    For k = 1 To mMarks
        If mTPlate(k) = i Then
            p = PlatePoint(v, i, mTAt(k, 0), mTAt(k, 1))
            EtchText v, mTText(k), p(0), p(1), 0.08
        End If
    Next k
    If mAskName Then
        NamePlace i, a, b, h
        p = PlatePoint(v, i, a, b)
        EtchText v, mName(i) & mSuffix(i), p(0), p(1), PaperHeight(h)
    End If
End Function

' The box belongs to a view, so its links read the cut list.
' That is the side view of the finished piece: the cut list of
' a flat configuration has other groups
Private Function InfoBox(ByVal v As Object, ByVal i As Long, ByVal cy As Double) As String
    Dim text As String
    Dim n As Object
    Dim an As Object

    mDraw.ActivateView v.GetName2
    mDraw.ClearSelection2 True
    v.SelectEntity v.GetVisibleEntities2(Nothing, 1)(0), False
    text = "PART: $PRPWLD:""NAME""" & mSuffix(i) & vbLf & _
        "MATERIAL: $PRPMODEL:""MATERIAL NAME""" & vbLf & _
        "PROFILE: $PRPWLD:""PROFILE""" & vbLf & "QTY: " & _
        IIf(mSuffix(i) = "", "$PRPWLD:""TOTAL""", "1*" & mQty & " =" & mQty)
    If mMethod(i) <> "" Then text = text & vbLf & "$PRPWLD:""METHOD"""
    text = text & vbLf & "VIEW SCALE: 1:" & mScale(i) & ClipText(i) & HoleText(i) & BendText(i)
    Set n = mDraw.InsertNote(text)
    If n Is Nothing Then
        InfoBox = "the information box was not created"
        Exit Function
    End If
    Set an = n.GetAnnotation
    an.SetLeader3 0, 0, True, False, False, False
    an.SetPosition2 11.7 * M, (cy + 1.2) * M, 0#
    mDraw.ClearSelection2 True
End Function

' Holes seen in the view, from its lower left corner
Private Function HoleText(ByVal i As Long) As String
    Dim h As Long
    Dim a As Double
    Dim b As Double
    Dim a1 As Double
    Dim b1 As Double
    Dim a2 As Double
    Dim b2 As Double

    Seen i, mLo(i, Dir1(mAx(i))), mLo(i, Dir2(mAx(i))), a1, b1
    Seen i, mHi(i, Dir1(mAx(i))), mHi(i, Dir2(mAx(i))), a2, b2
    If a2 < a1 Then a1 = a2
    If b2 < b1 Then b1 = b2
    For h = 1 To mHoles
        If mHPlate(h) = i Then
            If HoleText = "" Then HoleText = vbLf & "HOLES FROM THE LOWER LEFT CORNER:"
            Seen i, mHFlat(h, Dir1(mAx(i))), mHFlat(h, Dir2(mAx(i))), a, b
            HoleText = HoleText & vbLf & ChrW$(216) & Format$(mHDia(h), "0.000") & _
                "  X " & Format$(a - a1, "0.000") & "  Y " & Format$(b - b1, "0.000")
        End If
    Next h
End Function

Private Function ClipText(ByVal i As Long) As String
    Dim k As Long
    Dim x As Double
    Dim y As Double
    Dim xm As Double
    Dim ym As Double

    Seen i, (mLo(i, Dir1(mAx(i))) + mHi(i, Dir1(mAx(i)))) / 2#, (mLo(i, Dir2(mAx(i))) + mHi(i, Dir2(mAx(i)))) / 2#, xm, ym
    For k = 0 To 3
        If mClip(i, k) > 0# Then
            Seen i, IIf(k = 1 Or k = 2, mHi(i, Dir1(mAx(i))), mLo(i, Dir1(mAx(i)))), _
                IIf(k >= 2, mHi(i, Dir2(mAx(i))), mLo(i, Dir2(mAx(i)))), x, y
            ClipText = ClipText & vbLf & "CUT " & IIf(y < ym, "LOWER ", "UPPER ") & IIf(x < xm, "LEFT", "RIGHT") & _
                " CORNER " & Format$(mClip(i, k), "0.000") & " x 45" & ChrW$(176)
        End If
    Next k
End Function

Private Function BendText(ByVal i As Long) As String
    Dim b As Long
    Dim n As Long
    Dim x As Double
    Dim y As Double
    Dim x1 As Double
    Dim y1 As Double
    Dim x2 As Double
    Dim y2 As Double

    Seen i, mLo(i, Dir1(mAx(i))), mLo(i, Dir2(mAx(i))), x1, y1
    Seen i, mHi(i, Dir1(mAx(i))), mHi(i, Dir2(mAx(i))), x2, y2
    If x2 < x1 Then x1 = x2
    If y2 < y1 Then y1 = y2
    For b = 1 To mBends
        If mBP(b) = i Then
            If n = 0 Then BendText = vbLf & "BENDS FROM THE LOWER LEFT CORNER, K " & Format$(mK, "0.000") & ":"
            n = n + 1
            If mRun(i) = Dir1(mAx(i)) Then
                Seen i, 0#, BendPlace(b), x, y
            Else
                Seen i, BendPlace(b), 0#, x, y
            End If
            BendText = BendText & vbLf & "BEND " & n & ": " & _
                IIf(BendLevel(i), "Y " & Format$(y - y1, "0.000"), "X " & Format$(x - x1, "0.000")) & _
                "  " & IIf(BendIsUp(b), "UP", "DOWN") & " 90" & ChrW$(176) & "  R " & Format$(mR(i), "0.000")
        End If
    Next b
End Function

' True if the bend lines run left to right in the view
Private Function BendLevel(ByVal i As Long) As Boolean
    Dim x As Double
    Dim y As Double

    Seen i, IIf(mRun(i) = Dir1(mAx(i)), 1#, 0#), IIf(mRun(i) = Dir1(mAx(i)), 0#, 1#), x, y
    BendLevel = (Abs(x) > Abs(y))
End Function

' A free place for the name. The whole length of the text
' must be clear, so three heights are tried
Private Sub NamePlace(ByVal i As Long, ByRef pu As Double, ByRef pv As Double, ByRef high As Double)
    Dim r As Long
    Dim c As Long
    Dim k As Long
    Dim t As Long
    Dim u As Long
    Dim v As Long
    Dim half As Double
    Dim near As Double
    Dim d As Double
    Dim best As Double
    Dim x As Double
    Dim y As Double
    Dim du As Double
    Dim dv As Double

    u = Dir1(mAx(i))
    v = Dir2(mAx(i))
    ' Which direction of the plate runs left to right in the view
    Seen i, 1#, 0#, x, y
    du = Abs(x)
    dv = 1# - du
    For t = 0 To 2
        high = Choose(t + 1, 0.5, 0.375, 0.25)
        half = 0.375 * high * Len(mName(i) & mSuffix(i))
        d = 0.4375 * PaperHeight(high) * mScale(i) * Len(mName(i) & mSuffix(i))
        If d > half Then half = d
        best = -1000#
        For r = 1 To 19
            For c = 1 To 19
                x = mLo(i, u) + (mHi(i, u) - mLo(i, u)) * c / 20#
                y = mLo(i, v) + (mHi(i, v) - mLo(i, v)) * r / 20#
                near = 1000#
                For k = -4 To 4
                    d = FreeAt(i, x + du * half * k / 4#, y + dv * half * k / 4#)
                    If d < near Then near = d
                Next k
                If near > best + 0.01 Then
                    best = near
                    pu = x
                    pv = y
                End If
            Next c
        Next r
        If best >= 0.3 Then Exit Sub
    Next t
End Sub

' Etched height -> height of the same text on the paper
Private Function PaperHeight(ByVal high As Double) As Double
    PaperHeight = IIf(high > 0.4, 0.08, IIf(high > 0.3, 0.065, 0.05))
End Function

' Distance from a point of the flat piece to the nearest
' line, bend, hole, mark or edge. Negative outside
Private Function FreeAt(ByVal i As Long, ByVal x As Double, ByVal y As Double) As Double
    Dim u As Long
    Dim v As Long
    Dim k As Long
    Dim d As Double
    Dim n As Long
    Dim pu(0 To 8) As Double
    Dim pv(0 To 8) As Double

    u = Dir1(mAx(i))
    v = Dir2(mAx(i))
    FreeAt = 1000#
    For k = 1 To mLines
        If mEPlate(k) = i Then
            d = LineGap(x, y, mEAt(k, 0), mEAt(k, 1), mEAt(k, 2), mEAt(k, 3))
            If d < FreeAt Then FreeAt = d
        End If
    Next k
    For k = 1 To mBends
        If mBP(k) = i Then
            d = Abs(IIf(mRun(i) = u, y, x) - BendPlace(k))
            If d < FreeAt Then FreeAt = d
        End If
    Next k
    For k = 1 To mHoles
        If mHPlate(k) = i Then
            d = Sqr((x - mHFlat(k, u)) ^ 2 + (y - mHFlat(k, v)) ^ 2) - mHDia(k) / 2#
            If d < FreeAt Then FreeAt = d
        End If
    Next k
    For k = 1 To mMarks
        If mTPlate(k) = i Then
            d = Sqr((x - mTAt(k, 0)) ^ 2 + (y - mTAt(k, 1)) ^ 2) - 0.6
            If d < FreeAt Then FreeAt = d
        End If
    Next k
    If HasClips(i) Then
        n = PlateCorners(i, pu, pv)
        For k = 0 To n - 1
            d = LineGap(x, y, pu(k), pv(k), pu((k + 1) Mod n), pv((k + 1) Mod n))
            If d < FreeAt Then FreeAt = d
        Next k
        ' Beyond a cut corner there is no metal
        For k = 0 To 3
            If mClip(i, k) > 0# Then
                d = (IIf(k = 1 Or k = 2, mHi(i, u) - x, x - mLo(i, u)) + _
                    IIf(k >= 2, mHi(i, v) - y, y - mLo(i, v)) - mClip(i, k)) / Sqr(2#)
                If d < FreeAt Then FreeAt = d
            End If
        Next k
    End If
    For k = 1 To 4
        d = Choose(k, x - mLo(i, u), mHi(i, u) - x, y - mLo(i, v), mHi(i, v) - y)
        If d < FreeAt Then FreeAt = d
    Next k
End Function

Private Function LineGap(ByVal x As Double, ByVal y As Double, _
    ByVal x1 As Double, ByVal y1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double) As Double

    Dim t As Double

    t = ((x - x1) * (x2 - x1) + (y - y1) * (y2 - y1)) / ((x2 - x1) ^ 2 + (y2 - y1) ^ 2)
    If t < 0# Then t = 0#
    If t > 1# Then t = 1#
    LineGap = Sqr((x - x1 - t * (x2 - x1)) ^ 2 + (y - y1 - t * (y2 - y1)) ^ 2)
End Function

Private Sub EtchText(ByVal v As Object, ByVal text As String, _
    ByVal x As Double, ByVal y As Double, ByVal high As Double)

    Dim n As Object
    Dim an As Object
    Dim tf As Object
    Dim e As Variant

    mDraw.ActivateView v.GetName2
    mDraw.ClearSelection2 True
    Set n = mDraw.InsertNote(text)
    If n Is Nothing Then Err.Raise 5, , "etched text was not created"
    Set an = n.GetAnnotation
    Set tf = an.GetTextFormat(0)
    tf.CharHeight = high * M
    an.SetTextFormat 0, False, tf
    an.Layer = "ETCH"
    an.SetPosition2 x * M, y * M, 0#
    e = n.GetExtent
    an.SetPosition2 x * M - (e(3) - e(0)) / 2#, y * M + (e(4) - e(1)) / 2#, 0#
    mDraw.ClearSelection2 True
End Sub

Private Function Overall(ByVal v As Object, ByVal cx As Double, ByVal cy As Double, _
    ByVal halfW As Double, ByVal halfH As Double) As String

    Dim es As Variant
    Dim e As Variant
    Dim side(1 To 4) As Object
    Dim p As Variant
    Dim q As Variant
    Dim a As Variant
    Dim b As Variant
    Dim d As Object
    Dim old As Boolean
    Dim k As Long

    es = v.GetVisibleEntities2(Nothing, 1)
    For Each e In es
        If e.GetCurve.IsLine Then
            a = e.GetStartVertex.GetPoint
            b = e.GetEndVertex.GetPoint
            p = OnSheet(v, a(0) / M, a(1) / M, a(2) / M)
            q = OnSheet(v, b(0) / M, b(1) / M, b(2) / M)
            If Abs(p(0) - q(0)) < 0.0005 And Abs(p(1) - q(1)) > 0.01 Then
                If Abs(p(0) - cx + halfW) < 0.002 Then Set side(1) = e
                If Abs(p(0) - cx - halfW) < 0.002 Then Set side(2) = e
            ElseIf Abs(p(1) - q(1)) < 0.0005 And Abs(p(0) - q(0)) > 0.01 Then
                If Abs(p(1) - cy + halfH) < 0.002 Then Set side(3) = e
                If Abs(p(1) - cy - halfH) < 0.002 Then Set side(4) = e
            End If
        End If
    Next e
    For k = 1 To 4
        If side(k) Is Nothing Then
            Overall = "outline edge " & k & " not found"
            Exit Function
        End If
    Next k
    old = mApp.GetUserPreferenceToggle(8)
    mApp.SetUserPreferenceToggle 8, False
    mDraw.ActivateView v.GetName2
    mDraw.ClearSelection2 True
    v.SelectEntity side(1), False
    v.SelectEntity side(2), True
    ' A small size gets its number beside the arrows
    Set d = mDraw.AddHorizontalDimension2((cx + IIf(halfW < 0.3, halfW + 0.5, 0#)) * M, (cy - halfH - 0.35) * M, 0#)
    If d Is Nothing Then
        Overall = "no length dimension"
    Else
        d.SetPrecision3 3, 3, 3, 3
    End If
    Set d = Nothing
    mDraw.ClearSelection2 True
    v.SelectEntity side(3), False
    v.SelectEntity side(4), True
    Set d = mDraw.AddVerticalDimension2((cx + halfW + 0.45) * M, (cy + IIf(halfH < 0.2, halfH + 0.35, 0#)) * M, 0#)
    If d Is Nothing Then
        Overall = Overall & " no width dimension"
    Else
        d.SetPrecision3 3, 3, 3, 3
    End If
    mApp.SetUserPreferenceToggle 8, old
    mDraw.ClearSelection2 True
End Function

' ==========================================
' READ THE FINISHED DRAWING BACK
' ==========================================
Private Sub ReadDrawing()
    Dim sh As Variant
    Dim x As Variant
    Dim g As Variant
    Dim segs As Variant
    Dim tables As Variant
    Dim a As Object
    Dim r As Long
    Dim o As Variant
    Dim p As Variant
    Dim t As String

    For Each sh In mDraw.GetSheetNames
        mDraw.ActivateSheet sh
        tables = Empty
        tables = mDraw.GetFirstView.GetTableAnnotations
        If Not IsArray(tables) Then tables = Array()
        For Each x In tables
            If x.Type = 2 Then
                For r = 1 To x.RowCount - 1
                    Print #mLog, "BOM," & x.DisplayedText2(r, 0, False) & "," & x.DisplayedText2(r, 1, False) & "," & _
                        Replace(x.DisplayedText2(r, 2, False), ",", ";") & "," & x.DisplayedText2(r, 3, False)
                Next r
            End If
        Next x
        For Each x In mDraw.GetCurrentSheet.GetViews
            o = x.Position
            If x.IsExploded Then Print #mLog, "EXPLODED," & x.GetName2
            Print #mLog, "VIEW," & sh & "," & x.GetName2 & "," & x.GetOrientationName & "," & _
                N4(o(0) / M) & "," & N4(o(1) / M) & "," & Replace(CStr(x.ScaleDecimal), ",", ".")
            segs = Empty
            If Not x.GetSketch Is Nothing Then segs = x.GetSketch.GetSketchSegments
            If IsArray(segs) Then
                For Each g In segs
                    If g.GetType = 0 Then
                        Print #mLog, "LINE," & g.Layer & "," & N4(g.GetStartPoint2.x / M) & "," & N4(g.GetStartPoint2.y / M) & "," & _
                            N4(g.GetEndPoint2.x / M) & "," & N4(g.GetEndPoint2.y / M)
                    End If
                Next g
            End If
            If sh Like "PLATES*" Then Print #mLog, "SHOWN," & ShownBodies(x)
            p = OnSheet(x, 0#, 0#, 0#)
            Print #mLog, "ORIGIN," & N4(p(0)) & "," & N4(p(1))
            Set a = x.GetFirstAnnotation3
            Do While Not a Is Nothing
                p = a.GetPosition
                If a.GetType = 6 Then
                    t = a.GetSpecificAnnotation.GetText
                    If a.GetSpecificAnnotation.IsBomBalloon Then
                        t = "BALLOON " & a.GetSpecificAnnotation.GetBomBalloonText(True)
                    End If
                    Print #mLog, "NOTE," & a.Layer & "," & N4(p(0) / M) & "," & N4(p(1) / M) & "," & _
                        Replace(Replace(Replace(t, vbCr, ""), vbLf, "/"), ",", ";")
                ElseIf a.GetType = 4 Then
                    Print #mLog, "DIM," & N4(a.GetSpecificAnnotation.GetDimension2(0).GetSystemValue2("") / M) & "," & a.IsDangling
                End If
                Set a = a.GetNext3
            Loop
        Next x
    Next sh
    mDraw.ActivateSheet "ASSEMBLY"
End Sub

' ==========================================
' LASER FILES: outline and holes from the edges
' of the finished body, etched lines in yellow
' ==========================================
Private Function WriteLaserFiles(ByVal basePath As String) As String
    Dim i As Long
    Dim h As Double
    Dim k As Long
    Dim f As Integer
    Dim fc As Variant
    Dim e As Variant
    Dim nv As Variant
    Dim c As Variant
    Dim a As Variant
    Dim b As Variant
    Dim s As Double
    Dim hit As Object
    Dim path As String
    Dim x1 As Double
    Dim y1 As Double
    Dim x2 As Double
    Dim y2 As Double
    Dim pu As Double
    Dim pv As Double

    For i = 1 To mN
        If mShown(i) Then
            ShowState i
            s = IIf(mSide(i) < 0, -1#, 1#)
            Set hit = Nothing
            For Each fc In mBody(i).GetFaces
                If fc.GetSurface.IsPlane Then
                    nv = fc.Normal
                    If nv(mAx(i)) * s > 0.999 Then Set hit = fc
                End If
            Next fc
            If hit Is Nothing Then
                WriteLaserFiles = "no flat face on plate " & i
                Exit Function
            End If
            path = basePath & "_" & mName(i) & mSuffix(i) & ".dxf"
            If Dir$(path) <> "" Then
                WriteLaserFiles = "file exists: " & path
                Exit Function
            End If
            f = FreeFile
            Open path For Output As #f
            Print #f, "0" & vbCrLf & "SECTION" & vbCrLf & "2" & vbCrLf & "HEADER" & vbCrLf & _
                "9" & vbCrLf & "$ACADVER" & vbCrLf & "1" & vbCrLf & "AC1009" & vbCrLf & _
                "9" & vbCrLf & "$INSUNITS" & vbCrLf & "70" & vbCrLf & "1" & vbCrLf & "0" & vbCrLf & "ENDSEC"
            Print #f, "0" & vbCrLf & "SECTION" & vbCrLf & "2" & vbCrLf & "TABLES" & vbCrLf & _
                "0" & vbCrLf & "TABLE" & vbCrLf & "2" & vbCrLf & "LAYER" & vbCrLf & "70" & vbCrLf & "2"
            DxfLayer f, "CUT", 7
            DxfLayer f, "ETCH", 2
            Print #f, "0" & vbCrLf & "ENDTAB" & vbCrLf & "0" & vbCrLf & "ENDSEC" & vbCrLf & _
                "0" & vbCrLf & "SECTION" & vbCrLf & "2" & vbCrLf & "ENTITIES"
            For Each e In hit.GetEdges
                If e.GetCurve.IsLine Then
                    a = e.GetStartVertex.GetPoint
                    b = e.GetEndVertex.GetPoint
                    Seen i, a(Dir1(mAx(i))) / M, a(Dir2(mAx(i))) / M, x1, y1
                    Seen i, b(Dir1(mAx(i))) / M, b(Dir2(mAx(i))) / M, x2, y2
                    DxfLine f, "CUT", x1, y1, x2, y2
                ElseIf e.GetCurve.IsCircle Then
                    c = e.GetCurve.CircleParams
                    Seen i, c(Dir1(mAx(i))) / M, c(Dir2(mAx(i))) / M, x1, y1
                    Print #f, "0" & vbCrLf & "CIRCLE" & vbCrLf & "8" & vbCrLf & "CUT" & vbCrLf & _
                        "10" & vbCrLf & N6(x1) & vbCrLf & "20" & vbCrLf & N6(y1) & vbCrLf & _
                        "40" & vbCrLf & N6(c(6) / M)
                End If
            Next e
            For k = 1 To mLines
                If mEPlate(k) = i Then
                    Seen i, mEAt(k, 0), mEAt(k, 1), x1, y1
                    Seen i, mEAt(k, 2), mEAt(k, 3), x2, y2
                    DxfLine f, "ETCH", x1, y1, x2, y2
                End If
            Next k
            For k = 1 To mMarks
                If mTPlate(k) = i Then
                    Seen i, mTAt(k, 0), mTAt(k, 1), x1, y1
                    DxfText f, mTText(k), x1, y1, 0.5
                End If
            Next k
            If mAskName Then
                NamePlace i, pu, pv, h
                Seen i, pu, pv, x1, y1
                DxfText f, mName(i) & mSuffix(i), x1, y1, h
            End If
            Print #f, "0" & vbCrLf & "ENDSEC" & vbCrLf & "0" & vbCrLf & "EOF"
            Close #f
        End If
    Next i
End Function

Private Function N6(ByVal x As Double) As String
    N6 = Replace(Format$(x, "0.000000"), ",", ".")
End Function

Private Sub DxfLayer(ByVal f As Integer, ByVal nm As String, ByVal color As Long)
    Print #f, "0" & vbCrLf & "LAYER" & vbCrLf & "2" & vbCrLf & nm & vbCrLf & "70" & vbCrLf & "0" & vbCrLf & _
        "62" & vbCrLf & color & vbCrLf & "6" & vbCrLf & "CONTINUOUS"
End Sub

Private Sub DxfLine(ByVal f As Integer, ByVal layer As String, ByVal x1 As Double, _
    ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double)

    Print #f, "0" & vbCrLf & "LINE" & vbCrLf & "8" & vbCrLf & layer & vbCrLf & _
        "10" & vbCrLf & N6(x1) & vbCrLf & "20" & vbCrLf & N6(y1) & vbCrLf & _
        "11" & vbCrLf & N6(x2) & vbCrLf & "21" & vbCrLf & N6(y2)
End Sub

' Centred text
Private Sub DxfText(ByVal f As Integer, ByVal text As String, ByVal x As Double, ByVal y As Double, _
    ByVal high As Double)

    Print #f, "0" & vbCrLf & "TEXT" & vbCrLf & "8" & vbCrLf & "ETCH" & vbCrLf & _
        "10" & vbCrLf & N6(x) & vbCrLf & "20" & vbCrLf & N6(y) & vbCrLf & "40" & vbCrLf & N6(high) & vbCrLf & _
        "1" & vbCrLf & text & vbCrLf & "72" & vbCrLf & "1" & vbCrLf & "73" & vbCrLf & "2" & vbCrLf & _
        "11" & vbCrLf & N6(x) & vbCrLf & "21" & vbCrLf & N6(y)
End Sub
