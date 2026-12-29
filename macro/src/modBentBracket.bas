Attribute VB_Name = "modBentBracket"
Option Explicit

' ==========================================
' BENT BRACKET V2.0
' One profile, any number of bends of 5 to 135 deg,
' standard screw holes, optional countersinks.
'
' Side A is the sketched face. The material is on
' the left of side A when you walk along the profile.
' Leg lengths run on side A, sharp corner to sharp
' corner. A positive bend turns left, a negative one
' right. The angle is the bend angle: 0 is flat, 90 is
' a right angle.
' ==========================================

Private Const IN_M As Double = 0.0254
Private Const PI_N As Double = 3.14159265358979
Private Const TOL_IN As Double = 0.0001
Private Const TOL_ANGLE As Double = 0.01
Private Const MAX_ITEMS As Long = 20

' Example shop rules. Replace with your own.
Private Const CLEAR_FACTOR As Double = 2#
Private Const LAND_FACTOR As Double = 0.2

' Etched marks on the UP bend lines, inch: length of a mark
' and its distance from the nearest side edge
Public Const ETCH_LENGTH As Double = 0.375
Public Const ETCH_MARGIN As Double = 0.375

Public BBThickness As Double
Public BBRadius As Double
Public BBKFactor As Double
Public BBWidth As Double
Public BBLegCount As Long
Public BBLeg(1 To 20) As Double
Public BBBend(1 To 20) As Double
Public BBHoleCount As Long
Public BBHoleLeg(1 To 20) As Long
Public BBHoleAlong(1 To 20) As Double
Public BBHoleAcross(1 To 20) As Double
Public BBHoleScrew(1 To 20) As String
Public BBHoleFit(1 To 20) As String
Public BBHoleSunk(1 To 20) As Boolean
Public BBHoleAngle(1 To 20) As Double
Public BBHoleFace(1 To 20) As String

' Overall slot length, 0 for a round hole. A slot is
' as wide as the clearance hole for its screw.
Public BBSlotLength(1 To 20) As Double
Public BBSlotAcross(1 To 20) As Boolean

' Read back from the model, inch
Public BBMeasLeg(1 To 20) As Double
Public BBMeasSize(1 To 20) As Double
Public BBMeasLength(1 To 20) As Double
Public BBMeasAlong(1 To 20) As Double
Public BBMeasAcross(1 To 20) As Double

' Where the build stopped, written to the report
Public BBFailNote As String

' Names of the checks that did not match, in order
Public BBFailedChecks As String

' Calculated geometry, inch
Private mPX(1 To 21) As Double
Private mPY(1 To 21) As Double
Private mDX(1 To 20) As Double
Private mDY(1 To 20) As Double
Private mHoleMin(1 To 20) As Double
Private mHoleMax(1 To 20) As Double
Private mSinkDia(1 To 20) As Double

Private mZ0 As Double

' Where to look for the faces of the built part. Kept
' from the build, so a changed expectation cannot move it.
Private mFaceStart(1 To 20) As Double
Private mFaceEnd(1 To 20) As Double
Private mFaceWidth As Double
Private mCheckPath As String
Private mSpecName As String
Private mAllOK As Boolean

' ==========================================
' STANDARD DATA
' Clearance holes: ASME B18.2.8, min and max (in)
' Countersink diameter: theoretical sharp head
' diameter, ASME B18.3 flat head cap screws
' ==========================================
Public Function LookupScrew( _
    ByVal screw As String, _
    ByVal fit As String, _
    ByRef holeMin As Double, _
    ByRef holeMax As Double, _
    ByRef sinkDia As Double) As Boolean

    LookupScrew = True

    Select Case screw & " " & fit
        Case "#10 close": holeMin = 0.206: holeMax = 0.211
        Case "#10 normal": holeMin = 0.221: holeMax = 0.228
        Case "#10 loose": holeMin = 0.238: holeMax = 0.25
        Case "1/4 close": holeMin = 0.266: holeMax = 0.272
        Case "1/4 normal": holeMin = 0.281: holeMax = 0.29
        Case "1/4 loose": holeMin = 0.297: holeMax = 0.311
        Case "5/16 close": holeMin = 0.328: holeMax = 0.334
        Case "5/16 normal": holeMin = 0.344: holeMax = 0.354
        Case "5/16 loose": holeMin = 0.359: holeMax = 0.373
        Case Else: LookupScrew = False
    End Select

    Select Case screw
        Case "#10": sinkDia = 0.411
        Case "1/4": sinkDia = 0.531
        Case "5/16": sinkDia = 0.656
    End Select
End Function

' ==========================================
' CALCULATIONS (NO CAD)
' ==========================================
' Exact at multiples of 90, so right angles stay right
Private Function CosDeg(ByVal angle As Double) As Double
    CosDeg = Cos(angle * PI_N / 180#)
    If Abs(CosDeg) < 0.000000000001 Then CosDeg = 0#
End Function

Private Function SinDeg(ByVal angle As Double) As Double
    SinDeg = Sin(angle * PI_N / 180#)
    If Abs(SinDeg) < 0.000000000001 Then SinDeg = 0#
End Function

Private Function TanDeg(ByVal angle As Double) As Double
    TanDeg = Tan(angle * PI_N / 180#)
End Function

' Radius on side A: a left bend has the material inside
Private Function SideARadius(ByVal bendIndex As Long) As Double
    If BBBend(bendIndex) > 0# Then
        SideARadius = BBRadius + BBThickness
    Else
        SideARadius = BBRadius
    End If
End Function

' Length that a bend takes from the leg, up to the corner
Private Function Setback(ByVal bendIndex As Long) As Double
    Setback = SideARadius(bendIndex) * _
        TanDeg(Abs(BBBend(bendIndex)) / 2#)
End Function

Private Function BendAllowanceOf(ByVal bendIndex As Long) As Double
    BendAllowanceOf = Abs(BBBend(bendIndex)) * PI_N / 180# * _
        (BBRadius + BBKFactor * BBThickness)
End Function

Public Function StraightStart(ByVal leg As Long) As Double
    If leg > 1 Then StraightStart = Setback(leg - 1)
End Function

Public Function StraightEnd(ByVal leg As Long) As Double
    StraightEnd = BBLeg(leg)
    If leg < BBLegCount Then StraightEnd = StraightEnd - Setback(leg)
End Function

Public Function ExpectedFlatLength() As Double
    Dim i As Long
    Dim total As Double

    For i = 1 To BBLegCount
        total = total + StraightEnd(i) - StraightStart(i)
    Next i
    For i = 1 To BBLegCount - 1
        total = total + BendAllowanceOf(i)
    Next i

    ExpectedFlatLength = total
End Function

Public Function SinkDepth(ByVal h As Long) As Double
    SinkDepth = (mSinkDia(h) - mHoleMin(h)) / 2# / _
        TanDeg(BBHoleAngle(h) / 2#)
End Function

Private Sub CalculateProfile()
    Dim i As Long
    Dim heading As Double

    mPX(1) = 0#
    mPY(1) = 0#
    mDX(1) = 1#
    mDY(1) = 0#

    For i = 1 To BBLegCount
        If i > 1 Then
            heading = heading + BBBend(i - 1)
            mDX(i) = CosDeg(heading)
            mDY(i) = SinDeg(heading)
        End If
        mPX(i + 1) = mPX(i) + BBLeg(i) * mDX(i)
        mPY(i + 1) = mPY(i) + BBLeg(i) * mDY(i)
    Next i
End Sub

Private Sub ExpectedEnvelope( _
    ByRef sizeX As Double, _
    ByRef sizeY As Double, _
    ByRef minX As Double, _
    ByRef minY As Double)

    Dim i As Long
    Dim e As Long
    Dim s As Long
    Dim along As Double
    Dim x As Double
    Dim y As Double
    Dim maxX As Double
    Dim maxY As Double
    Dim sign As Double
    Dim cx As Double
    Dim cy As Double
    Dim ux As Double
    Dim uy As Double

    minX = 1E+30
    minY = 1E+30
    maxX = -1E+30
    maxY = -1E+30

    For i = 1 To BBLegCount
        For e = 0 To 1
            along = StraightStart(i)
            If e = 1 Then along = StraightEnd(i)
            For s = 0 To 1
                x = mPX(i) + along * mDX(i) - s * BBThickness * mDY(i)
                y = mPY(i) + along * mDY(i) + s * BBThickness * mDX(i)
                If x < minX Then minX = x
                If x > maxX Then maxX = x
                If y < minY Then minY = y
                If y > maxY Then maxY = y
            Next s
        Next e
    Next i

    ' The outside of a bend can reach further than the legs
    For i = 1 To BBLegCount - 1
        sign = 1#
        If BBBend(i) < 0# Then sign = -1#
        along = StraightEnd(i)
        cx = mPX(i) + along * mDX(i) - sign * SideARadius(i) * mDY(i)
        cy = mPY(i) + along * mDY(i) + sign * SideARadius(i) * mDX(i)

        For s = 0 To 3
            ux = CosDeg(90# * s)
            uy = SinDeg(90# * s)
            If InSweep(i, sign, ux, uy) Then
                x = cx + (BBRadius + BBThickness) * ux
                y = cy + (BBRadius + BBThickness) * uy
                If x < minX Then minX = x
                If x > maxX Then maxX = x
                If y < minY Then minY = y
                If y > maxY Then maxY = y
            End If
        Next s
    Next i

    sizeX = maxX - minX
    sizeY = maxY - minY
End Sub

' True if a direction from the bend centre lies between
' the two tangent points of bend i
Private Function InSweep( _
    ByVal i As Long, _
    ByVal sign As Double, _
    ByVal ux As Double, _
    ByVal uy As Double) As Boolean

    Dim ax As Double
    Dim ay As Double
    Dim bx As Double
    Dim by As Double

    ax = sign * mDY(i)
    ay = -sign * mDX(i)
    bx = sign * mDY(i + 1)
    by = -sign * mDX(i + 1)

    InSweep = (sign * (ax * uy - ay * ux) >= -0.000000001 And _
        sign * (ux * by - uy * bx) >= -0.000000001 And _
        ax * ux + ay * uy + bx * ux + by * uy > 0#)
End Function

' Returns "" when the part can be made
Public Function CheckBentBracket() As String
    Dim i As Long
    Dim leg As Long
    Dim outer As Double
    Dim outerAlong As Double
    Dim outerAcross As Double
    Dim margin As Double

    If BBThickness <= 0# Or BBRadius <= 0# Or BBWidth <= 0# Or _
        BBKFactor <= 0# Or BBKFactor > 0.5 Then
        CheckBentBracket = "Thickness, radius, K-factor or width out of range"
        Exit Function
    End If
    If BBLegCount < 2 Or BBLegCount > MAX_ITEMS Then
        CheckBentBracket = "Use 2 to 20 legs"
        Exit Function
    End If
    If BBMaterial <> "" And Not MaterialKnown() Then
        CheckBentBracket = "Material " & BBMaterial & _
            " is not in the table"
        Exit Function
    End If
    If EtchMarkCount() = 0 Then
        CheckBentBracket = "Too narrow for the etched bend marks"
        Exit Function
    End If

    For i = 1 To BBLegCount - 1
        If Abs(BBBend(i)) < 5# Or Abs(BBBend(i)) > 135# Then
            CheckBentBracket = "Bend " & i & _
                ": angle must be 5 to 135 degrees"
            Exit Function
        End If
    Next i

    For i = 1 To BBLegCount
        If StraightEnd(i) - StraightStart(i) < _
            CLEAR_FACTOR * BBThickness Then
            CheckBentBracket = "Leg " & i & " is too short to bend"
            Exit Function
        End If
    Next i

    margin = CLEAR_FACTOR * BBThickness - 0.000001

    For i = 1 To BBHoleCount
        leg = BBHoleLeg(i)

        If leg < 1 Or leg > BBLegCount Then
            CheckBentBracket = "Hole " & i & ": leg does not exist"
            Exit Function
        End If
        If Not LookupScrew(BBHoleScrew(i), BBHoleFit(i), _
            mHoleMin(i), mHoleMax(i), mSinkDia(i)) Then
            CheckBentBracket = "Hole " & i & ": screw or fit not in table"
            Exit Function
        End If
        If BBHoleFace(i) <> "A" And BBHoleFace(i) <> "B" Then
            CheckBentBracket = "Hole " & i & ": face must be A or B"
            Exit Function
        End If

        outer = mHoleMin(i) / 2#

        If BBHoleSunk(i) Then
            If BBHoleAngle(i) < 80# Or BBHoleAngle(i) > 100# Then
                CheckBentBracket = "Hole " & i & _
                    ": countersink angle must be 80 to 100"
                Exit Function
            End If
            If SinkDepth(i) > (1# - LAND_FACTOR) * BBThickness Then
                CheckBentBracket = "Hole " & i & ": countersink is " & _
                    Format(SinkDepth(i), "0.000") & _
                    " deep and too deep for this thickness"
                Exit Function
            End If
            outer = mSinkDia(i) / 2#
        End If

        outerAlong = outer
        outerAcross = outer

        If BBSlotLength(i) > 0# Then
            If BBSlotLength(i) <= mHoleMin(i) + 0.001 Then
                CheckBentBracket = "Hole " & i & _
                    ": slot must be longer than it is wide"
                Exit Function
            End If
            If BBSlotAcross(i) Then
                outerAcross = BBSlotLength(i) / 2#
            Else
                outerAlong = BBSlotLength(i) / 2#
            End If
        End If

        If BBHoleAlong(i) - outerAlong < StraightStart(leg) + margin Or _
            BBHoleAlong(i) + outerAlong > StraightEnd(leg) - margin Then
            CheckBentBracket = "Hole " & i & _
                ": too close to a bend or leg end"
            Exit Function
        End If
        If BBHoleAcross(i) - outerAcross < margin Or _
            BBHoleAcross(i) + outerAcross > BBWidth - margin Then
            CheckBentBracket = "Hole " & i & ": too close to the side edge"
            Exit Function
        End If
    Next i

    CalculateProfile
    CheckBentBracket = CheckCollision()
End Function

' Legs that are not neighbours must stay apart. Their
' middle lines are compared, bend zones are left out.
Private Function CheckCollision() As String
    Dim i As Long
    Dim j As Long
    Dim ax(1 To 2) As Double
    Dim ay(1 To 2) As Double
    Dim bx(1 To 2) As Double
    Dim by(1 To 2) As Double

    For i = 1 To BBLegCount - 2
        MiddleLine i, ax, ay
        For j = i + 2 To BBLegCount
            MiddleLine j, bx, by
            If SegmentGap(ax, ay, bx, by) < 1.05 * BBThickness Then
                CheckCollision = "Leg " & j & " runs into leg " & i
                Exit Function
            End If
        Next j
    Next i
End Function

Private Sub MiddleLine( _
    ByVal leg As Long, _
    ByRef x() As Double, _
    ByRef y() As Double)

    Dim e As Long
    Dim along As Double

    For e = 1 To 2
        along = StraightStart(leg)
        If e = 2 Then along = StraightEnd(leg)
        x(e) = mPX(leg) + along * mDX(leg) - BBThickness / 2# * mDY(leg)
        y(e) = mPY(leg) + along * mDY(leg) + BBThickness / 2# * mDX(leg)
    Next e
End Sub

' Shortest distance between two segments, 0 if they cross
Private Function SegmentGap( _
    ByRef ax() As Double, _
    ByRef ay() As Double, _
    ByRef bx() As Double, _
    ByRef by() As Double) As Double

    Dim e As Long
    Dim gap As Double

    If SideOf(ax, ay, bx(1), by(1)) * SideOf(ax, ay, bx(2), by(2)) < 0# _
        And SideOf(bx, by, ax(1), ay(1)) * _
        SideOf(bx, by, ax(2), ay(2)) < 0# Then Exit Function

    SegmentGap = 1E+30
    For e = 1 To 2
        gap = PointGap(ax, ay, bx(e), by(e))
        If gap < SegmentGap Then SegmentGap = gap
        gap = PointGap(bx, by, ax(e), ay(e))
        If gap < SegmentGap Then SegmentGap = gap
    Next e
End Function

Private Function SideOf( _
    ByRef x() As Double, _
    ByRef y() As Double, _
    ByVal px As Double, _
    ByVal py As Double) As Double

    SideOf = (x(2) - x(1)) * (py - y(1)) - (y(2) - y(1)) * (px - x(1))
End Function

Private Function PointGap( _
    ByRef x() As Double, _
    ByRef y() As Double, _
    ByVal px As Double, _
    ByVal py As Double) As Double

    Dim s As Double
    Dim dx As Double
    Dim dy As Double

    dx = x(2) - x(1)
    dy = y(2) - y(1)
    s = ((px - x(1)) * dx + (py - y(1)) * dy) / (dx ^ 2 + dy ^ 2)
    If s < 0# Then s = 0#
    If s > 1# Then s = 1#
    PointGap = Sqr((px - x(1) - s * dx) ^ 2 + (py - y(1) - s * dy) ^ 2)
End Function

' ==========================================
' BUILD AND READ BACK
' ==========================================
Public Sub NoteFail(ByVal text As String)
    Debug.Print "BENT BRACKET: " & text
    If BBFailNote <> "" Then BBFailNote = BBFailNote & "; "
    BBFailNote = BBFailNote & text
End Sub

Public Function BuildBentBracket( _
    ByVal swApp As Object, _
    ByVal specName As String, _
    ByVal checkPath As String) As Boolean

    Dim swModel As Object
    Dim attempt As Long
    Dim i As Long
    Dim built As Boolean

    mSpecName = specName
    mCheckPath = checkPath
    BBFailNote = ""

    ' The API flag for the material side is checked
    ' against the model, not trusted.
    For attempt = 0 To 1
        Set swModel = CreateProfilePart(swApp, attempt = 1)
        If Not swModel Is Nothing Then
            If MaterialOnLeft(swModel) Then
                built = True
                Exit For
            End If
        End If
        CloseUnsaved swApp
    Next attempt

    If Not built Then
        NoteFail "profile not created as specified"
        Exit Function
    End If

    For i = 1 To BBHoleCount
        If Not AddHole(swApp, swModel, i) Then
            NoteFail "hole " & i & " failed"
            Exit Function
        End If
    Next i

    swModel.ForceRebuild3 False
    swModel.ShowNamedView2 "*Isometric", 7
    swModel.ViewZoomtofit2

    For i = 1 To BBLegCount
        mFaceStart(i) = StraightStart(i)
        mFaceEnd(i) = StraightEnd(i)
    Next i
    mFaceWidth = BBWidth

    BuildBentBracket = ReadBack(swApp, swModel)
End Function

Public Sub CloseUnsaved(ByVal swApp As Object)
    Dim swModel As Object

    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then Exit Sub
    If swModel.GetPathName = "" Then swApp.CloseDoc swModel.GetTitle
End Sub

Private Function CreateProfilePart( _
    ByVal swApp As Object, _
    ByVal thickenFlag As Boolean) As Object

    Dim swModel As Object
    Dim swPlane As Object
    Dim swSketchFeat As Object
    Dim swCBA As Object
    Dim swFeat As Object
    Dim i As Long

    Set swModel = swApp.NewPart
    If swModel Is Nothing Then Exit Function
    Set swModel = swApp.ActiveDoc

    Set swPlane = swModel.FeatureByName("Front Plane")
    If swPlane Is Nothing Then
        NoteFail "Front Plane not found"
        Exit Function
    End If

    swModel.ClearSelection2 True
    swPlane.Select2 False, 0
    swModel.SketchManager.InsertSketch True

    swModel.SetAddToDB True
    For i = 1 To BBLegCount
        swModel.SketchManager.CreateLine _
            mPX(i) * IN_M, mPY(i) * IN_M, 0#, _
            mPX(i + 1) * IN_M, mPY(i + 1) * IN_M, 0#
    Next i
    swModel.SetAddToDB False
    swModel.SketchManager.InsertSketch True

    Set swSketchFeat = LastSketch(swModel)
    If swSketchFeat Is Nothing Then Exit Function
    swModel.ClearSelection2 True
    swSketchFeat.Select2 False, 0

    Set swCBA = swModel.FeatureManager.CreateCustomBendAllowance()
    swCBA.KFactor = BBKFactor

    Set swFeat = swModel.FeatureManager.InsertSheetMetalBaseFlange2( _
        BBThickness * IN_M, thickenFlag, BBRadius * IN_M, _
        BBWidth * IN_M, 0#, False, 0, 0, 1, swCBA, _
        True, 2, 0.0001, 0.0001, 0.5, True, False, True, True)

    If swFeat Is Nothing Then
        NoteFail "base flange call returned nothing"
        Exit Function
    End If

    swModel.ForceRebuild3 False
    Set CreateProfilePart = swModel
End Function

Public Function LastSketch(ByVal swModel As Object) As Object
    Dim swFeat As Object

    Set swFeat = swModel.FirstFeature
    Do While Not swFeat Is Nothing
        If swFeat.GetTypeName2 = "ProfileFeature" Then
            Set LastSketch = swFeat
        End If
        Set swFeat = swFeat.GetNextFeature
    Loop
End Function

Private Function MaterialOnLeft(ByVal swModel As Object) As Boolean
    Dim swPart As SldWorks.PartDoc
    Dim along As Double
    Dim vBox As Variant

    Set swPart = swModel
    vBox = swPart.GetPartBox(True)
    If Not IsArray(vBox) Then Exit Function

    mZ0 = vBox(2) / IN_M
    If vBox(5) / IN_M < mZ0 Then mZ0 = vBox(5) / IN_M

    along = (StraightStart(1) + StraightEnd(1)) / 2#

    MaterialOnLeft = _
        Not FindFace(swModel, 1, along, BBWidth / 2#, "A") Is Nothing And _
        Not FindFace(swModel, 1, along, BBWidth / 2#, "B") Is Nothing
End Function

' Model coordinates (inch) of a point on a leg
Private Sub LegPoint( _
    ByVal leg As Long, _
    ByVal along As Double, _
    ByVal across As Double, _
    ByVal side As String, _
    ByRef x As Double, _
    ByRef y As Double, _
    ByRef z As Double)

    Dim t As Double

    If side = "B" Then t = BBThickness
    x = mPX(leg) + along * mDX(leg) - t * mDY(leg)
    y = mPY(leg) + along * mDY(leg) + t * mDX(leg)
    z = mZ0 + across
End Sub

Public Function BodyFaces(ByVal swModel As Object) As Variant
    Dim swPart As SldWorks.PartDoc
    Dim vBodies As Variant
    Dim swBody As Object

    Set swPart = swModel
    vBodies = swPart.GetBodies2(0, False)
    If Not IsArray(vBodies) Then Exit Function
    If UBound(vBodies) <> LBound(vBodies) Then Exit Function

    Set swBody = vBodies(LBound(vBodies))
    BodyFaces = swBody.GetFaces
End Function

' Planar face, square to the leg, that contains the point
Private Function FindFace( _
    ByVal swModel As Object, _
    ByVal leg As Long, _
    ByVal along As Double, _
    ByVal across As Double, _
    ByVal side As String) As Object

    Dim vFaces As Variant
    Dim vNormal As Variant
    Dim vNear As Variant
    Dim swFace As Object
    Dim swSurf As Object
    Dim i As Long
    Dim x As Double
    Dim y As Double
    Dim z As Double

    LegPoint leg, along, across, side, x, y, z
    vFaces = BodyFaces(swModel)
    If Not IsArray(vFaces) Then Exit Function

    For i = LBound(vFaces) To UBound(vFaces)
        Set swFace = vFaces(i)
        Set swSurf = swFace.GetSurface
        If swSurf.IsPlane Then
            vNormal = swFace.Normal
            If Abs(vNormal(0) * mDY(leg) - vNormal(1) * mDX(leg)) > 0.999 Then
                vNear = swFace.GetClosestPointOn(x * IN_M, y * IN_M, z * IN_M)
                If Distance(vNear(0) / IN_M, vNear(1) / IN_M, _
                    vNear(2) / IN_M, x, y, z) < TOL_IN Then
                    Set FindFace = swFace
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

Private Function Distance( _
    ByVal x1 As Double, ByVal y1 As Double, ByVal z1 As Double, _
    ByVal x2 As Double, ByVal y2 As Double, ByVal z2 As Double) As Double

    Distance = Sqr((x1 - x2) ^ 2 + (y1 - y2) ^ 2 + (z1 - z2) ^ 2)
End Function

' ==========================================
' HOLES
' ==========================================
Private Function AddHole( _
    ByVal swApp As Object, _
    ByVal swModel As Object, _
    ByVal h As Long) As Boolean

    Dim swFace As Object
    Dim swEntity As SldWorks.Entity
    Dim swSketch As Object
    Dim swSketchFeat As Object
    Dim swFeat As Object
    Dim sx As Double
    Dim sy As Double
    Dim attempt As Long
    Dim depth As Double

    Set swFace = FindFace(swModel, BBHoleLeg(h), _
        BBHoleAlong(h), BBHoleAcross(h), BBHoleFace(h))
    If swFace Is Nothing Then
        NoteFail "face for hole not found"
        Exit Function
    End If

    swModel.ClearSelection2 True
    Set swEntity = swFace
    swEntity.Select4 False, Nothing
    swModel.SketchManager.InsertSketch True
    Set swSketch = swModel.GetActiveSketch2
    If swSketch Is Nothing Then Exit Function

    swModel.SetAddToDB True
    If BBSlotLength(h) > 0# Then
        SketchSlot swApp, swModel, swSketch, h
    Else
        SketchPoint swApp, swSketch, h, 0#, 0#, sx, sy
        swModel.SketchManager.CreateCircleByRadius _
            sx, sy, 0#, mHoleMin(h) / 2# * IN_M
    End If
    swModel.SetAddToDB False
    swModel.SketchManager.InsertSketch True

    Set swSketchFeat = LastSketch(swModel)
    depth = (BBThickness + 0.001) * IN_M

    ' Blind, not through all: other legs may lie behind
    For attempt = 0 To 1
        swModel.ClearSelection2 True
        swSketchFeat.Select2 False, 0
        Set swFeat = swModel.FeatureManager.FeatureCut3( _
            True, False, attempt = 1, 0, 0, depth, depth, _
            False, False, False, False, 0, 0, False, False, _
            False, False, False, True, True, True, True, _
            False, 0, 0, False)
        If Not swFeat Is Nothing Then Exit For
    Next attempt
    If swFeat Is Nothing Then
        NoteFail "cut returned nothing"
        Exit Function
    End If

    swFeat.Name = "Hole_" & h

    If BBHoleSunk(h) Then
        AddHole = AddCountersink(swModel, h)
    Else
        AddHole = True
    End If
End Function

' Sketch coordinates (metre) of a point beside the hole centre.
' u runs along the slot, v runs across it (inch).
Private Sub SketchPoint( _
    ByVal swApp As Object, _
    ByVal swSketch As Object, _
    ByVal h As Long, _
    ByVal u As Double, _
    ByVal v As Double, _
    ByRef sx As Double, _
    ByRef sy As Double)

    Dim swPoint As Object
    Dim vPoint As Variant
    Dim coords(0 To 2) As Double
    Dim along As Double
    Dim across As Double
    Dim x As Double
    Dim y As Double
    Dim z As Double

    along = BBHoleAlong(h) + u
    across = BBHoleAcross(h) + v
    If BBSlotAcross(h) Then
        along = BBHoleAlong(h) + v
        across = BBHoleAcross(h) + u
    End If

    LegPoint BBHoleLeg(h), along, across, BBHoleFace(h), x, y, z
    coords(0) = x * IN_M
    coords(1) = y * IN_M
    coords(2) = z * IN_M
    vPoint = coords
    Set swPoint = swApp.GetMathUtility.CreatePoint((vPoint))
    Set swPoint = swPoint.MultiplyTransform(swSketch.ModelToSketchTransform)
    vPoint = swPoint.ArrayData
    sx = vPoint(0)
    sy = vPoint(1)
End Sub

' Two lines and two half circles. Arcs go through three
' points, so a mirrored sketch cannot turn them inside out.
Private Sub SketchSlot( _
    ByVal swApp As Object, _
    ByVal swModel As Object, _
    ByVal swSketch As Object, _
    ByVal h As Long)

    Dim px(1 To 6) As Double
    Dim py(1 To 6) As Double
    Dim c As Double
    Dim w As Double

    w = mHoleMin(h) / 2#
    c = BBSlotLength(h) / 2# - w

    SketchPoint swApp, swSketch, h, -c, w, px(1), py(1)
    SketchPoint swApp, swSketch, h, c, w, px(2), py(2)
    SketchPoint swApp, swSketch, h, c + w, 0#, px(3), py(3)
    SketchPoint swApp, swSketch, h, c, -w, px(4), py(4)
    SketchPoint swApp, swSketch, h, -c, -w, px(5), py(5)
    SketchPoint swApp, swSketch, h, -c - w, 0#, px(6), py(6)

    With swModel.SketchManager
        .CreateLine px(1), py(1), 0#, px(2), py(2), 0#
        .Create3PointArc px(2), py(2), 0#, px(4), py(4), 0#, _
            px(3), py(3), 0#
        .CreateLine px(4), py(4), 0#, px(5), py(5), 0#
        .Create3PointArc px(5), py(5), 0#, px(1), py(1), 0#, _
            px(6), py(6), 0#
    End With
End Sub

Private Function AddCountersink( _
    ByVal swModel As Object, _
    ByVal h As Long) As Boolean

    Dim swEdge As Object
    Dim swEntity As SldWorks.Entity
    Dim swFeat As Object
    Dim d1 As Double
    Dim d2 As Double
    Dim dia As Double
    Dim angle As Double
    Dim attempt As Long

    For attempt = 0 To 1
        Set swEdge = HoleEdge(swModel, h)
        If swEdge Is Nothing Then
            NoteFail "countersink edge not found"
            Exit Function
        End If

        d1 = (mSinkDia(h) - mHoleMin(h)) / 2# * IN_M
        d2 = SinkDepth(h) * IN_M
        If attempt = 1 Then
            d1 = SinkDepth(h) * IN_M
            d2 = (mSinkDia(h) - mHoleMin(h)) / 2# * IN_M
        End If

        swModel.ClearSelection2 True
        Set swEntity = swEdge
        swEntity.Select4 False, Nothing
        ' Measured in SOLIDWORKS 2026: the two distances go in
        ' Width and OtherDist. In VertexChamDist1/2, as the API
        ' help suggests, the call returns nothing.
        Set swFeat = swModel.FeatureManager.InsertFeatureChamfer( _
            4, 2, d1, 0#, d2, 0#, 0#, 0#)

        If swFeat Is Nothing Then
            NoteFail "chamfer returned nothing"
        Else
            If Not MeasureSink(swModel, h, dia, angle) Then
                NoteFail "countersink cone not measured"
            Else
                If Abs(dia - mSinkDia(h)) <= TOL_IN Then
                    swFeat.Name = "Countersink_" & h
                    AddCountersink = True
                    BBFailNote = ""
                    Exit Function
                End If
                NoteFail "countersink measured " & Format(dia, "0.00000") & _
                    " x " & Format(angle, "0.000") & " deg"
            End If
            ' Distances landed on the wrong sides: undo, swap
            swModel.ClearSelection2 True
            swFeat.Select2 False, 0
            swModel.EditDelete
        End If
    Next attempt
End Function

Private Function HoleEdge( _
    ByVal swModel As Object, _
    ByVal h As Long) As Object

    Dim swFace As Object
    Dim swEdge As Object
    Dim swCurve As Object
    Dim vEdges As Variant
    Dim vCircle As Variant
    Dim i As Long
    Dim x As Double
    Dim y As Double
    Dim z As Double

    ' The hole removed the centre, so probe beside it
    Set swFace = FindFace(swModel, BBHoleLeg(h), _
        BBHoleAlong(h), BBHoleAcross(h) + mSinkDia(h) / 2#, BBHoleFace(h))
    If swFace Is Nothing Then Exit Function

    LegPoint BBHoleLeg(h), BBHoleAlong(h), BBHoleAcross(h), _
        BBHoleFace(h), x, y, z

    vEdges = swFace.GetEdges
    For i = LBound(vEdges) To UBound(vEdges)
        Set swEdge = vEdges(i)
        Set swCurve = swEdge.GetCurve
        If swCurve.IsCircle Then
            vCircle = swCurve.CircleParams
            If Distance(vCircle(0) / IN_M, vCircle(1) / IN_M, _
                vCircle(2) / IN_M, x, y, z) < 0.01 Then
                Set HoleEdge = swEdge
                Exit Function
            End If
        End If
    Next i
End Function

' Distance from a point to the axis of hole h
Private Function OffAxis( _
    ByVal h As Long, _
    ByVal px As Double, _
    ByVal py As Double, _
    ByVal pz As Double, _
    ByRef along As Double, _
    ByRef across As Double) As Double

    Dim leg As Long

    leg = BBHoleLeg(h)
    along = (px - mPX(leg)) * mDX(leg) + (py - mPY(leg)) * mDY(leg)
    across = pz - mZ0
    OffAxis = Sqr((along - BBHoleAlong(h)) ^ 2 + _
        (across - BBHoleAcross(h)) ^ 2)
End Function

' A hole in a parallel leg can share the axis, so the
' point must also lie within this leg's thickness.
Private Function InLeg( _
    ByVal h As Long, _
    ByVal px As Double, _
    ByVal py As Double) As Boolean

    Dim leg As Long
    Dim t As Double

    leg = BBHoleLeg(h)
    t = -(px - mPX(leg)) * mDY(leg) + (py - mPY(leg)) * mDX(leg)
    InLeg = (t > -0.002 And t < BBThickness + 0.002)
End Function

Private Function MeasureHole( _
    ByVal swModel As Object, _
    ByVal h As Long, _
    ByRef dia As Double, _
    ByRef along As Double, _
    ByRef across As Double) As Boolean

    MeasureHole = MeasureRound(swModel, h, _
        BBHoleAlong(h), BBHoleAcross(h), dia, along, across)
End Function

' Both rounded ends must be where the spec puts them
Private Function MeasureSlot( _
    ByVal swModel As Object, _
    ByVal h As Long, _
    ByRef slotWidth As Double, _
    ByRef slotLength As Double, _
    ByRef along As Double, _
    ByRef across As Double) As Boolean

    Dim c As Double
    Dim dAlong As Double
    Dim dAcross As Double
    Dim w1 As Double
    Dim a1 As Double
    Dim c1 As Double
    Dim w2 As Double
    Dim a2 As Double
    Dim c2 As Double

    c = (BBSlotLength(h) - mHoleMin(h)) / 2#
    dAlong = c
    If BBSlotAcross(h) Then
        dAlong = 0#
        dAcross = c
    End If

    If Not MeasureRound(swModel, h, BBHoleAlong(h) - dAlong, _
        BBHoleAcross(h) - dAcross, w1, a1, c1) Then Exit Function
    If Not MeasureRound(swModel, h, BBHoleAlong(h) + dAlong, _
        BBHoleAcross(h) + dAcross, w2, a2, c2) Then Exit Function

    ' Report the end that is further from the expected width
    slotWidth = w1
    If Abs(w2 - mHoleMin(h)) > Abs(w1 - mHoleMin(h)) Then slotWidth = w2

    slotLength = Sqr((a2 - a1) ^ 2 + (c2 - c1) ^ 2) + (w1 + w2) / 2#
    along = (a1 + a2) / 2#
    across = (c1 + c2) / 2#
    MeasureSlot = True
End Function

' Cylinder in this leg with its axis near a given place
Private Function MeasureRound( _
    ByVal swModel As Object, _
    ByVal h As Long, _
    ByVal nearAlong As Double, _
    ByVal nearAcross As Double, _
    ByRef dia As Double, _
    ByRef along As Double, _
    ByRef across As Double) As Boolean

    Dim vFaces As Variant
    Dim vCyl As Variant
    Dim vEdges As Variant
    Dim vCircle As Variant
    Dim swFace As Object
    Dim swSurf As Object
    Dim swEdge As Object
    Dim swCurve As Object
    Dim i As Long
    Dim j As Long
    Dim offset As Double

    vFaces = BodyFaces(swModel)
    If Not IsArray(vFaces) Then Exit Function

    For i = LBound(vFaces) To UBound(vFaces)
        Set swFace = vFaces(i)
        Set swSurf = swFace.GetSurface
        If swSurf.IsCylinder Then
            vCyl = swSurf.CylinderParams
            If Abs(vCyl(5)) < 0.001 Then
                vEdges = swFace.GetEdges
                For j = LBound(vEdges) To UBound(vEdges)
                    Set swEdge = vEdges(j)
                    Set swCurve = swEdge.GetCurve
                    If swCurve.IsCircle Then
                        vCircle = swCurve.CircleParams
                        offset = OffAxis(h, vCircle(0) / IN_M, _
                            vCircle(1) / IN_M, vCircle(2) / IN_M, _
                            along, across)
                        offset = Sqr((along - nearAlong) ^ 2 + _
                            (across - nearAcross) ^ 2)
                        If offset < 0.01 And InLeg(h, _
                            vCircle(0) / IN_M, vCircle(1) / IN_M) Then
                            dia = 2# * vCyl(6) / IN_M
                            MeasureRound = True
                            Exit Function
                        End If
                    End If
                Next j
            End If
        End If
    Next i
End Function

' Diameter and angle from the two circles of the cone
Private Function MeasureSink( _
    ByVal swModel As Object, _
    ByVal h As Long, _
    ByRef dia As Double, _
    ByRef angle As Double) As Boolean

    Dim vFaces As Variant
    Dim vEdges As Variant
    Dim vC1 As Variant
    Dim vC2 As Variant
    Dim swFace As Object
    Dim swSurf As Object
    Dim swEdge As Object
    Dim swCurve1 As Object
    Dim swCurve2 As Object
    Dim i As Long
    Dim a As Double
    Dim c As Double
    Dim height As Double

    vFaces = BodyFaces(swModel)
    If Not IsArray(vFaces) Then Exit Function

    For i = LBound(vFaces) To UBound(vFaces)
        Set swFace = vFaces(i)
        Set swSurf = swFace.GetSurface
        If swSurf.IsCone Then
            vEdges = swFace.GetEdges
            If UBound(vEdges) - LBound(vEdges) = 1 Then
                Set swEdge = vEdges(LBound(vEdges))
                Set swCurve1 = swEdge.GetCurve
                Set swEdge = vEdges(UBound(vEdges))
                Set swCurve2 = swEdge.GetCurve
                If swCurve1.IsCircle And swCurve2.IsCircle Then
                    vC1 = swCurve1.CircleParams
                    vC2 = swCurve2.CircleParams
                    If OffAxis(h, vC1(0) / IN_M, vC1(1) / IN_M, _
                        vC1(2) / IN_M, a, c) < 0.01 And _
                        InLeg(h, vC1(0) / IN_M, vC1(1) / IN_M) Then
                        height = Distance(vC1(0), vC1(1), vC1(2), _
                            vC2(0), vC2(1), vC2(2))
                        If height <= 0# Then Exit Function
                        dia = vC1(6)
                        If vC2(6) > dia Then dia = vC2(6)
                        dia = 2# * dia / IN_M
                        angle = 2# * Atn(Abs(vC1(6) - vC2(6)) / height) _
                            * 180# / PI_N
                        MeasureSink = True
                        Exit Function
                    End If
                End If
            End If
        End If
    Next i
End Function

' ==========================================
' LEGS, BEND ANGLES AND SIZES
' ==========================================

' Side A face of a leg. The point is close to the bend,
' where the hole rules keep the metal free.
Private Function SideAFace( _
    ByVal swModel As Object, _
    ByVal leg As Long) As Object

    Dim along As Double

    If leg > 1 Then
        along = mFaceStart(leg) + BBThickness
    Else
        along = mFaceEnd(leg) - BBThickness
    End If
    Set SideAFace = FindFace(swModel, leg, along, _
        mFaceWidth / 2#, "A")
End Function

' Side A as a line in the XY plane: a point and the
' direction of travel, both taken from the model
Private Function SideALine( _
    ByVal swModel As Object, _
    ByVal leg As Long, _
    ByRef px As Double, _
    ByRef py As Double, _
    ByRef dx As Double, _
    ByRef dy As Double) As Boolean

    Dim swFace As Object
    Dim vNormal As Variant
    Dim vPlane As Variant

    Set swFace = SideAFace(swModel, leg)
    If swFace Is Nothing Then Exit Function

    vNormal = swFace.Normal
    vPlane = swFace.GetSurface.PlaneParams
    px = vPlane(3) / IN_M
    py = vPlane(4) / IN_M
    ' Outward normal of side A points right of the travel
    dx = -vNormal(1)
    dy = vNormal(0)
    SideALine = True
End Function

Private Function CrossPoint( _
    ByVal swModel As Object, _
    ByVal leg1 As Long, _
    ByVal leg2 As Long, _
    ByRef x As Double, _
    ByRef y As Double) As Boolean

    Dim p1 As Double
    Dim q1 As Double
    Dim a1 As Double
    Dim b1 As Double
    Dim p2 As Double
    Dim q2 As Double
    Dim a2 As Double
    Dim b2 As Double
    Dim d As Double
    Dim s As Double

    If Not SideALine(swModel, leg1, p1, q1, a1, b1) Then Exit Function
    If Not SideALine(swModel, leg2, p2, q2, a2, b2) Then Exit Function
    d = a1 * b2 - b1 * a2
    If Abs(d) < 0.001 Then Exit Function

    s = ((p2 - p1) * b2 - (q2 - q1) * a2) / d
    x = p1 + s * a1
    y = q1 + s * b1
    CrossPoint = True
End Function

' Sharp corner to sharp corner, or to the sheet end
Private Function MeasureLeg( _
    ByVal swModel As Object, _
    ByVal leg As Long, _
    ByRef length As Double) As Boolean

    Dim x1 As Double
    Dim y1 As Double
    Dim x2 As Double
    Dim y2 As Double

    If leg = 1 Then
        If Not SheetEnd(swModel, leg, -1#, x1, y1) Then Exit Function
    Else
        If Not CrossPoint(swModel, leg - 1, leg, x1, y1) Then Exit Function
    End If
    If leg = BBLegCount Then
        If Not SheetEnd(swModel, leg, 1#, x2, y2) Then Exit Function
    Else
        If Not CrossPoint(swModel, leg, leg + 1, x2, y2) Then Exit Function
    End If

    length = Sqr((x2 - x1) ^ 2 + (y2 - y1) ^ 2)
    MeasureLeg = True
End Function

' Outermost corner of the side A face along the travel
Private Function SheetEnd( _
    ByVal swModel As Object, _
    ByVal leg As Long, _
    ByVal sign As Double, _
    ByRef x As Double, _
    ByRef y As Double) As Boolean

    Dim swFace As Object
    Dim swEdge As Object
    Dim swVertex As Object
    Dim vEdges As Variant
    Dim vPoint As Variant
    Dim px As Double
    Dim py As Double
    Dim dx As Double
    Dim dy As Double
    Dim s As Double
    Dim best As Double
    Dim i As Long

    If Not SideALine(swModel, leg, px, py, dx, dy) Then Exit Function
    Set swFace = SideAFace(swModel, leg)
    vEdges = swFace.GetEdges
    best = -1E+30

    For i = LBound(vEdges) To UBound(vEdges)
        Set swEdge = vEdges(i)
        Set swVertex = swEdge.GetStartVertex
        If Not swVertex Is Nothing Then
            vPoint = swVertex.GetPoint
            s = sign * (vPoint(0) * dx + vPoint(1) * dy)
            If s > best Then
                best = s
                x = vPoint(0) / IN_M
                y = vPoint(1) / IN_M
                SheetEnd = True
            End If
        End If
    Next i
End Function

' Signed angle between the side A faces of two legs
Private Function MeasureBend( _
    ByVal swModel As Object, _
    ByVal bendIndex As Long, _
    ByRef angle As Double) As Boolean

    Dim px As Double
    Dim py As Double
    Dim a1 As Double
    Dim b1 As Double
    Dim a2 As Double
    Dim b2 As Double
    Dim c As Double
    Dim s As Double

    If Not SideALine(swModel, bendIndex, px, py, a1, b1) Then Exit Function
    If Not SideALine(swModel, bendIndex + 1, px, py, a2, b2) _
        Then Exit Function

    c = a1 * a2 + b1 * b2
    s = a1 * b2 - b1 * a2
    If Abs(c) < 0.000000001 Then
        angle = 90# * Sgn(s)
    Else
        angle = Atn(s / c) * 180# / PI_N
        If c < 0# Then angle = angle + 180# * Sgn(s)
    End If
    MeasureBend = True
End Function

' Exact size of the body, rounded bends included
Private Function MeasureEnvelope( _
    ByVal swModel As Object, _
    ByRef sizeX As Double, _
    ByRef sizeY As Double, _
    ByRef sizeZ As Double) As Boolean

    Dim swPart As SldWorks.PartDoc
    Dim swBody As SldWorks.Body2
    Dim vBodies As Variant

    Set swPart = swModel
    vBodies = swPart.GetBodies2(0, False)
    If Not IsArray(vBodies) Then Exit Function
    If UBound(vBodies) <> LBound(vBodies) Then Exit Function
    Set swBody = vBodies(LBound(vBodies))

    sizeX = BodySpan(swBody, 1#, 0#, 0#)
    sizeY = BodySpan(swBody, 0#, 1#, 0#)
    sizeZ = BodySpan(swBody, 0#, 0#, 1#)
    MeasureEnvelope = (sizeX > 0# And sizeY > 0# And sizeZ > 0#)
End Function

Public Function BodySpan( _
    ByVal swBody As SldWorks.Body2, _
    ByVal ux As Double, _
    ByVal uy As Double, _
    ByVal uz As Double) As Double

    Dim x As Double
    Dim y As Double
    Dim z As Double
    Dim hi As Double
    Dim lo As Double

    If swBody.GetExtremePoint(ux, uy, uz, x, y, z) = False Then Exit Function
    hi = x * ux + y * uy + z * uz
    If swBody.GetExtremePoint(-ux, -uy, -uz, x, y, z) = False _
        Then Exit Function
    lo = x * ux + y * uy + z * uz
    BodySpan = (hi - lo) / IN_M
End Function

' The flat sheet keeps the direction of the leg that
' SOLIDWORKS holds fixed: the one in which it is thin.
Private Function MeasureFlatSize( _
    ByVal swApp As Object, _
    ByVal swModel As Object, _
    ByRef sizeX As Double, _
    ByRef sizeY As Double, _
    ByRef sizeZ As Double) As Boolean

    Dim swPart As SldWorks.PartDoc
    Dim swBody As SldWorks.Body2
    Dim vBodies As Variant
    Dim leg As Long
    Dim thin As Double

    If FlattenPart(swApp) Then
        Set swPart = swModel
        vBodies = swPart.GetBodies2(0, False)
        If IsArray(vBodies) Then
            Set swBody = vBodies(LBound(vBodies))
            sizeX = 1E+30
            For leg = 1 To BBLegCount
                thin = BodySpan(swBody, -mDY(leg), mDX(leg), 0#)
                If thin > 0# And thin < sizeX Then
                    sizeX = thin
                    sizeY = BodySpan(swBody, mDX(leg), mDY(leg), 0#)
                End If
            Next leg
            sizeZ = BodySpan(swBody, 0#, 0#, 1#)
            MeasureFlatSize = (sizeY > 0# And sizeZ > 0#)
        End If
    End If

    ' Always refold, even after a failed flatten
    If Not RefoldPart(swApp) Then MeasureFlatSize = False
End Function

' ==========================================
' COMPARE THE MODEL WITH THE SPEC
' ==========================================
Private Sub Check( _
    ByVal name As String, _
    ByVal expected As Double, _
    ByVal measured As Double, _
    ByVal tolerance As Double)

    Dim result As String
    Dim f As Integer

    result = "PASS"
    If Abs(expected - measured) > tolerance Then
        result = "FAIL"
        mAllOK = False
        BBFailedChecks = Trim$(BBFailedChecks & " " & name)
    End If

    f = FreeFile
    Open mCheckPath For Append As #f
    Print #f, mSpecName & "," & name & "," & _
        Format(expected, "0.00000") & "," & _
        Format(measured, "0.00000") & "," & result
    Close #f
End Sub

Private Sub Sort3(ByRef a As Double, ByRef b As Double, ByRef c As Double)
    Dim t As Double

    If a > b Then t = a: a = b: b = t
    If b > c Then t = b: b = c: c = t
    If a > b Then t = a: a = b: b = t
End Sub

Private Function ReadBack( _
    ByVal swApp As Object, _
    ByVal swModel As Object) As Boolean

    Dim swFeat As Object
    Dim swData As Object
    Dim swCBA As Object
    Dim x As Double
    Dim y As Double
    Dim z As Double
    Dim eX As Double
    Dim eY As Double
    Dim eZ As Double
    Dim dia As Double
    Dim along As Double
    Dim across As Double
    Dim angle As Double
    Dim slotLen As Double
    Dim i As Long
    Dim found As Boolean

    mAllOK = True
    BBFailedChecks = ""

    Set swFeat = swModel.FirstFeature
    Do While Not swFeat Is Nothing
        If swFeat.GetTypeName2 = "SheetMetal" And Not found Then
            Set swData = swFeat.GetDefinition
            Set swCBA = swData.GetCustomBendAllowance
            Check "thickness", BBThickness, swData.thickness / IN_M, TOL_IN
            Check "inside_radius", BBRadius, swData.BendRadius / IN_M, TOL_IN
            Check "k_factor", BBKFactor, swCBA.KFactor, TOL_IN
            found = True
        End If
        Set swFeat = swFeat.GetNextFeature
    Loop
    If Not found Then Exit Function

    For i = 1 To BBLegCount
        If Not MeasureLeg(swModel, i, x) Then
            NoteFail "leg " & i & " not found in model"
            Exit Function
        End If
        Check "leg_" & i & "_length", BBLeg(i), x, TOL_IN
        BBMeasLeg(i) = x
    Next i
    For i = 1 To BBLegCount - 1
        If Not MeasureBend(swModel, i, angle) Then
            NoteFail "bend " & i & " not measured"
            Exit Function
        End If
        Check "bend_" & i & "_angle", BBBend(i), angle, TOL_ANGLE
    Next i

    ExpectedEnvelope eX, eY, x, y
    If Not MeasureEnvelope(swModel, x, y, z) Then
        NoteFail "folded size not measured"
        Exit Function
    End If
    Check "folded_x", eX, x, TOL_IN
    Check "folded_y", eY, y, TOL_IN
    Check "folded_width", BBWidth, z, TOL_IN

    For i = 1 To BBHoleCount
        If BBSlotLength(i) > 0# Then
            If Not MeasureSlot(swModel, i, dia, slotLen, _
                along, across) Then
                NoteFail "slot " & i & " not found in model"
                Exit Function
            End If
            Check "hole_" & i & "_slot_width", mHoleMin(i), dia, TOL_IN
            Check "hole_" & i & "_slot_length", _
                BBSlotLength(i), slotLen, TOL_IN
        Else
            If Not MeasureHole(swModel, i, dia, along, across) Then
                NoteFail "hole " & i & " not found in model"
                Exit Function
            End If
            Check "hole_" & i & "_diameter", mHoleMin(i), dia, TOL_IN
        End If
        Check "hole_" & i & "_along", BBHoleAlong(i), along, TOL_IN
        Check "hole_" & i & "_across", BBHoleAcross(i), across, TOL_IN
        BBMeasSize(i) = dia
        BBMeasLength(i) = slotLen
        BBMeasAlong(i) = along
        BBMeasAcross(i) = across

        If BBHoleSunk(i) Then
            If Not MeasureSink(swModel, i, dia, angle) Then Exit Function
            Check "hole_" & i & "_sink_diameter", mSinkDia(i), dia, TOL_IN
            Check "hole_" & i & "_sink_angle", BBHoleAngle(i), angle, TOL_ANGLE
        End If
    Next i

    ' The flat part lies in the plane of the fixed leg, so
    ' the three sizes are compared from small to large.
    If Not MeasureFlatSize(swApp, swModel, x, y, z) Then
        NoteFail "flat size not measured"
        Exit Function
    End If
    eX = BBThickness
    eY = BBWidth
    eZ = ExpectedFlatLength()
    Sort3 x, y, z
    Sort3 eX, eY, eZ
    Check "flat_small", eX, x, TOL_IN
    Check "flat_middle", eY, y, TOL_IN
    Check "flat_large", eZ, z, TOL_IN

    ReadBack = mAllOK
End Function

Public Function HoleNote(ByVal h As Long) As String
    If BBSlotLength(h) > 0# Then
        HoleNote = "Slot " & h & ": " & BBHoleScrew(h) & " " & _
            BBHoleFit(h) & " fit, width " & _
            Format(mHoleMin(h), "0.000") & " to " & _
            Format(mHoleMax(h), "0.000") & ", length " & _
            Format(BBSlotLength(h), "0.000") & " " & _
            IIf(BBSlotAcross(h), "across", "along") & " the leg"
        Exit Function
    End If

    HoleNote = "Hole " & h & ": " & BBHoleScrew(h) & " " & BBHoleFit(h) & _
        " fit, diameter " & Format(mHoleMin(h), "0.000") & " to " & _
        Format(mHoleMax(h), "0.000")
    If BBHoleSunk(h) Then
        HoleNote = HoleNote & ", countersink " & _
            Format(mSinkDia(h), "0.000") & " x " & _
            Format(BBHoleAngle(h), "0") & " deg on side " & BBHoleFace(h)
    End If
End Function

' ==========================================
' FOR NEGATIVE TESTS
' Change what is expected, then compare the
' unchanged model again.
' ==========================================
Public Sub ExpectOtherHole( _
    ByVal h As Long, _
    ByVal holeDelta As Double, _
    ByVal sinkDelta As Double)

    mHoleMin(h) = mHoleMin(h) + holeDelta
    mSinkDia(h) = mSinkDia(h) + sinkDelta
End Sub

Public Function RecheckBentBracket(ByVal swApp As Object) As Boolean
    BBFailNote = ""
    RecheckBentBracket = ReadBack(swApp, swApp.ActiveDoc)
End Function

' ==========================================
' FOR THE DRAWING
' ==========================================
Public Sub LegGeometry( _
    ByVal leg As Long, _
    ByRef px As Double, _
    ByRef py As Double, _
    ByRef dx As Double, _
    ByRef dy As Double)

    px = mPX(leg)
    py = mPY(leg)
    dx = mDX(leg)
    dy = mDY(leg)
End Sub

Public Sub BentEnvelope(ByRef sizeX As Double, ByRef sizeY As Double)
    Dim minX As Double
    Dim minY As Double

    ExpectedEnvelope sizeX, sizeY, minX, minY
End Sub

Public Sub BentCorner(ByRef minX As Double, ByRef minY As Double)
    Dim sizeX As Double
    Dim sizeY As Double

    ExpectedEnvelope sizeX, sizeY, minX, minY
End Sub

Public Sub RecordCheck( _
    ByVal name As String, _
    ByVal expected As Double, _
    ByVal measured As Double)

    Check name, expected, measured, TOL_IN
End Sub

' For the other part modules
Public Sub StartChecks(ByVal specName As String, ByVal path As String)
    mSpecName = specName
    mCheckPath = path
    BBFailNote = ""
    ResetChecks
End Sub

Public Sub ResetChecks()
    mAllOK = True
    BBFailedChecks = ""
End Sub

Public Function ChecksPassed() As Boolean
    ChecksPassed = mAllOK
End Function

Public Function HoleSizeText(ByVal h As Long) As String
    HoleSizeText = Format(BBMeasSize(h), "0.000")
    If BBSlotLength(h) > 0# Then
        HoleSizeText = HoleSizeText & " x " & _
            Format(BBMeasLength(h), "0.000") & " SLOT"
    ElseIf BBHoleSunk(h) Then
        HoleSizeText = HoleSizeText & " CSK " & _
            Format(mSinkDia(h), "0.000") & " x " & _
            Format(BBHoleAngle(h), "0") & " DEG"
    End If
End Function

' Bend line i, from the start of the flat sheet
Public Function BendLineAlong(ByVal bendIndex As Long) As Double
    Dim i As Long
    Dim total As Double

    For i = 1 To bendIndex
        total = total + StraightEnd(i) - StraightStart(i) + _
            BendAllowanceOf(i)
    Next i
    BendLineAlong = total - BendAllowanceOf(bendIndex) / 2#
End Function

' The flat sheet is shown from the side where most bends
' go up, because only that face is etched
Public Function FlatIsFlipped() As Boolean
    Dim i As Long
    Dim balance As Long

    For i = 1 To BBLegCount - 1
        balance = balance + Sgn(BBBend(i))
    Next i
    FlatIsFlipped = (balance < 0)
End Function

Public Function BendIsUp(ByVal bendIndex As Long) As Boolean
    BendIsUp = ((BBBend(bendIndex) > 0#) <> FlatIsFlipped())
End Function

' Two marks per bend line, one in the middle of a narrow
' part, 0 if there is no room
Public Function EtchMarkCount( _
    Optional ByVal lineLength As Double = 0#) As Long

    If lineLength = 0# Then lineLength = BBWidth
    If lineLength > 2# * (ETCH_MARGIN + ETCH_LENGTH) Then
        EtchMarkCount = 2
    ElseIf lineLength >= 2# * ETCH_MARGIN + ETCH_LENGTH - 0.000001 Then
        EtchMarkCount = 1
    End If
End Function

' Start of a mark, from one end of the bend line
Public Function EtchStart( _
    ByVal mark As Long, _
    Optional ByVal lineLength As Double = 0#) As Double

    If lineLength = 0# Then lineLength = BBWidth
    If EtchMarkCount(lineLength) = 1 Then
        EtchStart = (lineLength - ETCH_LENGTH) / 2#
    ElseIf mark = 1 Then
        EtchStart = ETCH_MARGIN
    Else
        EtchStart = lineLength - ETCH_MARGIN - ETCH_LENGTH
    End If
End Function

' Distance of a hole from the start of the flat sheet
Public Function FlatAlong(ByVal h As Long) As Double
    Dim i As Long
    Dim total As Double

    For i = 1 To BBHoleLeg(h) - 1
        total = total + StraightEnd(i) - StraightStart(i) + _
            BendAllowanceOf(i)
    Next i
    FlatAlong = total + BBHoleAlong(h) - StraightStart(BBHoleLeg(h))
End Function
