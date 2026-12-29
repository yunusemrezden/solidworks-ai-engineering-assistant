Attribute VB_Name = "modTray"
Option Explicit

' ==========================================
' TRAY V1.0
' A rectangular base with 90 degree flanges on 2 to 4
' sides. The flat sheet is sketched with its corner
' reliefs, then all flanges are bent up at once.
'
' Coordinates: x and y run along the base, seen from the
' open side, from the outside front left corner. All
' sizes are outside sizes in inch.
' Sides: 1 front, 2 right, 3 back, 4 left.
' ==========================================

Private Const IN_M As Double = 0.0254
Private Const PI_N As Double = 3.14159265358979
Private Const CLEAR_FACTOR As Double = 2#

Public TrayActive As Boolean
Public TrayLength As Double
Public TrayWidth As Double
Public TrayFlange(1 To 4) As Double
Public TrayRelief As Double
Public TrayGap As Double

Public TrayHoleCount As Long
Public TrayHoleX(1 To 20) As Double
Public TrayHoleY(1 To 20) As Double
Public TrayHoleScrew(1 To 20) As String
Public TrayHoleFit(1 To 20) As String
Public TraySlotLength(1 To 20) As Double
Public TraySlotAlongY(1 To 20) As Boolean

' Read back from the model
Public TrayMeasFlange(1 To 4) As Double
Public TrayMeasGap As Double

' Outline of the flat sheet. A true flag marks a corner
' arc that runs from this point to the next one.
Private mX(1 To 60) As Double
Private mY(1 To 60) As Double
Private mArc(1 To 60) As Boolean
Private mCount As Long
Private mBaseZ As Double

' ==========================================
' CALCULATIONS (NO CAD)
' ==========================================
' From the outside to the start of the bend
Private Function Setback() As Double
    Setback = BBRadius + BBThickness
End Function

Private Function Allowance() As Double
    Allowance = PI_N / 2# * (BBRadius + BBKFactor * BBThickness)
End Function

' A wall ends here, so that the inner edges of two
' neighbours are one weld gap apart
Private Function WallEnd() As Double
    WallEnd = BBThickness + TrayGap / Sqr(2#)
End Function

' Outer edge of a flange in the flat sheet, measured from
' the outside of the folded part, negative is further out
Private Function FlatEdge(ByVal side As Long) As Double
    If TrayFlange(side) > 0# Then
        FlatEdge = 2# * Setback() - Allowance() - TrayFlange(side)
    End If
End Function

Private Function NextSide(ByVal side As Long) As Long
    NextSide = side Mod 4 + 1
End Function

Private Function SideLength(ByVal side As Long) As Double
    SideLength = TrayLength
    If side = 2 Or side = 4 Then SideLength = TrayWidth
End Function

' Point beside corner "side", between side and the next
' one. u runs back along the side, v along the next side.
Private Sub CornerPoint( _
    ByVal side As Long, _
    ByVal u As Double, _
    ByVal v As Double, _
    ByRef x As Double, _
    ByRef y As Double)

    Select Case side
        Case 1: x = TrayLength - u: y = v
        Case 2: x = TrayLength - v: y = TrayWidth - u
        Case 3: x = u: y = TrayWidth - v
        Case 4: x = v: y = u
    End Select
End Sub

Private Sub AddPoint( _
    ByVal side As Long, _
    ByVal u As Double, _
    ByVal v As Double, _
    Optional ByVal arcToNext As Boolean = False)

    mCount = mCount + 1
    CornerPoint side, u, v, mX(mCount), mY(mCount)
    mArc(mCount) = arcToNext
End Sub

Private Sub CalculateOutline()
    Dim side As Long
    Dim s As Double
    Dim e As Double
    Dim bendEnd As Double
    Dim w As Double

    mCount = 0
    s = Setback()
    e = WallEnd()
    w = TrayRelief

    ' The walls grow towards the corner a little above the
    ' bend, not right on its edge
    bendEnd = s - Allowance() - w / 2#

    For side = 1 To 4
        If TrayFlange(side) > 0# And _
            TrayFlange(NextSide(side)) > 0# Then
            AddPoint side, e, FlatEdge(side)
            AddPoint side, e, bendEnd
            AddPoint side, s + w, bendEnd
            AddPoint side, s + w, s + w / 2#, True
            AddPoint side, s + w / 2#, s + w
            AddPoint side, bendEnd, s + w
            AddPoint side, bendEnd, e
            AddPoint side, FlatEdge(NextSide(side)), e
        Else
            AddPoint side, FlatEdge(NextSide(side)), FlatEdge(side)
        End If
    Next side
End Sub

' Bend line of a side, in the flat sheet
Public Sub TrayBendLine( _
    ByVal side As Long, _
    ByRef x1 As Double, _
    ByRef y1 As Double, _
    ByRef x2 As Double, _
    ByRef y2 As Double)

    Dim a As Double
    Dim b As Double
    Dim v As Double

    v = Setback() - Allowance() / 2#
    a = SideLength(side)
    If TrayFlange((side + 2) Mod 4 + 1) > 0# Then
        a = a - Setback() - TrayRelief
    End If
    If TrayFlange(NextSide(side)) > 0# Then
        b = Setback() + TrayRelief
    End If
    CornerPoint side, a, v, x1, y1
    CornerPoint side, b, v, x2, y2
End Sub

Public Function TrayBendLength(ByVal side As Long) As Double
    Dim x1 As Double
    Dim y1 As Double
    Dim x2 As Double
    Dim y2 As Double

    TrayBendLine side, x1, y1, x2, y2
    TrayBendLength = Sqr((x2 - x1) ^ 2 + (y2 - y1) ^ 2)
End Function

Public Sub TrayFlatSize( _
    ByRef minX As Double, _
    ByRef minY As Double, _
    ByRef sizeX As Double, _
    ByRef sizeY As Double)

    minX = FlatEdge(4)
    minY = FlatEdge(1)
    sizeX = TrayLength - FlatEdge(2) - minX
    sizeY = TrayWidth - FlatEdge(3) - minY
End Sub

Public Function TrayCutLength() As Double
    Dim i As Long
    Dim k As Long
    Dim total As Double
    Dim d As Double
    Dim dMax As Double
    Dim sink As Double

    For i = 1 To mCount
        k = i Mod mCount + 1
        If mArc(i) Then
            total = total + PI_N / 2# * TrayRelief / 2#
        Else
            total = total + _
                Sqr((mX(k) - mX(i)) ^ 2 + (mY(k) - mY(i)) ^ 2)
        End If
    Next i
    For i = 1 To TrayHoleCount
        If LookupScrew(TrayHoleScrew(i), TrayHoleFit(i), _
            d, dMax, sink) Then
            total = total + PI_N * d
            If TraySlotLength(i) > 0# Then
                total = total + 2# * (TraySlotLength(i) - d)
            End If
        End If
    Next i
    TrayCutLength = total
End Function

Public Function TrayVolume() As Double
    Dim i As Long
    Dim k As Long
    Dim area As Double
    Dim side As Long
    Dim d As Double
    Dim dMax As Double
    Dim sink As Double

    For i = 1 To mCount
        k = i Mod mCount + 1
        area = area + (mX(i) * mY(k) - mX(k) * mY(i)) / 2#
        If mArc(i) Then
            area = area - (TrayRelief / 2#) ^ 2 * (PI_N / 4# - 0.5)
        End If
    Next i

    ' Bent metal is longer at its middle than the flat sheet
    For side = 1 To 4
        If TrayFlange(side) > 0# Then
            area = area + TrayBendLength(side) * _
                (PI_N / 2# * (BBRadius + BBThickness / 2#) - Allowance())
        End If
    Next side

    For i = 1 To TrayHoleCount
        If LookupScrew(TrayHoleScrew(i), TrayHoleFit(i), _
            d, dMax, sink) Then
            area = area - PI_N / 4# * d * d
            If TraySlotLength(i) > 0# Then
                area = area - d * (TraySlotLength(i) - d)
            End If
        End If
    Next i
    TrayVolume = area * BBThickness
End Function

' Returns "" when the part can be made
Public Function CheckTray() As String
    Dim side As Long
    Dim count As Long
    Dim h As Long
    Dim d As Double
    Dim dMax As Double
    Dim sink As Double
    Dim halfX As Double
    Dim halfY As Double
    Dim margin As Double
    Dim longest As Double
    Dim shortest As Double

    If BBThickness <= 0# Or BBRadius <= 0# Or _
        BBKFactor <= 0# Or BBKFactor > 0.5 Then
        CheckTray = "Thickness, radius or K-factor out of range"
        Exit Function
    End If
    If BBMaterial <> "" And Not MaterialKnown() Then
        CheckTray = "Material " & BBMaterial & " is not in the table"
        Exit Function
    End If
    If TrayRelief < 0.03 Or TrayRelief > 0.5 Or _
        TrayGap < 0.01 Or TrayGap > 0.5 Then
        CheckTray = "Relief must be 0.03 to 0.5 and weld gap 0.01 to 0.5"
        Exit Function
    End If
    If WallEnd() >= Setback() + TrayRelief Then
        CheckTray = "Weld gap is too wide for this radius and relief"
        Exit Function
    End If

    margin = CLEAR_FACTOR * BBThickness - 0.000001
    shortest = 1E+30

    For side = 1 To 4
        If TrayFlange(side) > 0# Then
            count = count + 1
            If TrayFlange(side) - Setback() - TrayRelief / 2# < margin Then
                CheckTray = "Flange " & side & " is too short to bend"
                Exit Function
            End If
            If TrayBendLength(side) < 2# * ETCH_MARGIN + ETCH_LENGTH Then
                CheckTray = "Side " & side & _
                    " is too short for the etched bend marks"
                Exit Function
            End If
            If TrayBendLength(side) > longest Then
                longest = TrayBendLength(side)
            End If
            If TrayFlange(side) < shortest Then
                shortest = TrayFlange(side)
            End If
        End If
    Next side
    If count < 2 Then
        CheckTray = "A tray needs 2 to 4 flanges"
        Exit Function
    End If

    For h = 1 To TrayHoleCount
        If Not LookupScrew(TrayHoleScrew(h), TrayHoleFit(h), _
            d, dMax, sink) Then
            CheckTray = "Hole " & h & ": screw or fit not in table"
            Exit Function
        End If
        halfX = d / 2#
        halfY = d / 2#
        If TraySlotLength(h) > 0# Then
            If TraySlotLength(h) <= d + 0.001 Then
                CheckTray = "Hole " & h & _
                    ": slot must be longer than it is wide"
                Exit Function
            End If
            If TraySlotAlongY(h) Then
                halfY = TraySlotLength(h) / 2#
            Else
                halfX = TraySlotLength(h) / 2#
            End If
        End If
        If TrayHoleX(h) - halfX < BaseStart(4) + margin Or _
            TrayHoleX(h) + halfX > TrayLength - BaseStart(2) - margin Or _
            TrayHoleY(h) - halfY < BaseStart(1) + margin Or _
            TrayHoleY(h) + halfY > TrayWidth - BaseStart(3) - margin Then
            CheckTray = "Hole " & h & ": too close to a bend or edge"
            Exit Function
        End If
    Next h

    CalculateOutline

    ' The press brake estimate and the information box read
    ' these: the longest bend with the shortest flange
    BBLegCount = 2
    BBBend(1) = 90#
    BBLeg(1) = TrayLength
    If TrayWidth < TrayLength Then BBLeg(1) = TrayWidth
    BBLeg(2) = shortest
    BBWidth = longest
    BBHoleCount = 0
End Function

' Start of the flat part of the base at a side
Private Function BaseStart(ByVal side As Long) As Double
    If TrayFlange(side) > 0# Then BaseStart = Setback()
End Function

' ==========================================
' BUILD
' ==========================================
Public Function BuildTray( _
    ByVal swApp As Object, _
    ByVal specName As String, _
    ByVal checkPath As String) As Boolean

    Dim swModel As Object
    Dim attempt As Long
    Dim built As Boolean

    StartChecks specName, checkPath

    ' The bend direction is checked on the model
    For attempt = 0 To 1
        Set swModel = CreateTray(swApp, attempt = 1)
        If Not swModel Is Nothing Then
            If BendsUp(swModel) Then
                built = True
                Exit For
            End If
        End If
        CloseUnsaved swApp
    Next attempt
    If Not built Then
        NoteFail "tray not created as specified"
        Exit Function
    End If

    BBFailNote = ""
    swModel.ForceRebuild3 False
    swModel.ShowNamedView2 "*Isometric", 7
    swModel.ViewZoomtofit2
    BuildTray = ReadBackTray(swApp)
End Function

Private Function CreateTray( _
    ByVal swApp As Object, _
    ByVal flip As Boolean) As Object

    Dim swModel As Object
    Dim swPlane As Object
    Dim swSketchFeat As Object
    Dim swCBA As Object
    Dim swFeat As Object
    Dim swFace As Object
    Dim swEntity As SldWorks.Entity
    Dim swSketch As Object
    Dim i As Long
    Dim side As Long
    Dim x1 As Double
    Dim y1 As Double
    Dim x2 As Double
    Dim y2 As Double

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
    SketchOutline swModel
    For i = 1 To TrayHoleCount
        SketchTrayHole swModel, i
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
        BBThickness * IN_M, False, BBRadius * IN_M, _
        0#, 0#, False, 0, 0, 1, swCBA, _
        True, 2, 0.0001, 0.0001, 0.5, True, False, True, True)
    If swFeat Is Nothing Then
        NoteFail "base flange call returned nothing"
        Exit Function
    End If
    swModel.ForceRebuild3 False

    mBaseZ = BodyLow(swModel)
    Set swFace = BaseFace(swModel, 1#)
    If swFace Is Nothing Then
        NoteFail "base face not found"
        Exit Function
    End If

    ' All bend lines in one sketch on the inner face
    swModel.ClearSelection2 True
    Set swEntity = swFace
    swEntity.Select4 False, Nothing
    swModel.SketchManager.InsertSketch True
    Set swSketch = swModel.GetActiveSketch2
    swModel.SetAddToDB True
    For side = 1 To 4
        If TrayFlange(side) > 0# Then
            TrayBendLine side, x1, y1, x2, y2
            ToSketch swApp, swSketch, x1, y1
            ToSketch swApp, swSketch, x2, y2
            swModel.SketchManager.CreateLine x1, y1, 0#, x2, y2, 0#
        End If
    Next side
    swModel.SetAddToDB False
    swModel.SketchManager.InsertSketch True

    Set swSketchFeat = LastSketch(swModel)
    Set swFace = BaseFace(swModel, 1#)
    swModel.ClearSelection2 True
    swSketchFeat.Select2 False, 0
    swModel.Extension.SelectByID2 "", "FACE", _
        TrayLength / 2# * IN_M, FixedY() * IN_M, _
        (mBaseZ + BBThickness) * IN_M, True, 0, Nothing, 0

    Set swFeat = swModel.FeatureManager.InsertSheetMetal3dBend( _
        PI_N / 2#, True, BBRadius * IN_M, flip, 0, swCBA)
    If swFeat Is Nothing Then
        NoteFail "sketched bend call returned nothing"
        Exit Function
    End If
    swModel.ForceRebuild3 False
    Set CreateTray = swModel
End Function

' A y value at half length that no hole covers
Private Function FixedY() As Double
    Dim k As Long
    Dim h As Long
    Dim free As Boolean

    For k = 1 To 19
        FixedY = Setback() + TrayRelief + _
            (TrayWidth - 2# * (Setback() + TrayRelief)) * k / 20#
        free = True
        For h = 1 To TrayHoleCount
            If Abs(TrayHoleX(h) - TrayLength / 2#) < _
                0.2 + TraySlotLength(h) And _
                Abs(TrayHoleY(h) - FixedY) < _
                0.2 + TraySlotLength(h) Then free = False
        Next h
        If free Then Exit Function
    Next k
End Function

Private Sub ToSketch( _
    ByVal swApp As Object, _
    ByVal swSketch As Object, _
    ByRef x As Double, _
    ByRef y As Double)

    Dim coords(0 To 2) As Double
    Dim vPoint As Variant
    Dim swPoint As Object

    coords(0) = x * IN_M
    coords(1) = y * IN_M
    coords(2) = (mBaseZ + BBThickness) * IN_M
    vPoint = coords
    Set swPoint = swApp.GetMathUtility.CreatePoint((vPoint))
    Set swPoint = swPoint.MultiplyTransform(swSketch.ModelToSketchTransform)
    vPoint = swPoint.ArrayData
    x = vPoint(0)
    y = vPoint(1)
End Sub

Private Sub SketchOutline(ByVal swModel As Object)
    Dim i As Long
    Dim k As Long
    Dim cx As Double
    Dim cy As Double
    Dim q As Double
    Dim qx As Double
    Dim qy As Double

    For i = 1 To mCount
        k = i Mod mCount + 1
        If mArc(i) Then
            ' Middle of the quarter arc, away from the corner
            CornerPoint ArcSide(i), _
                Setback() + TrayRelief / 2#, _
                Setback() + TrayRelief / 2#, cx, cy
            q = Sqr(0.5)
            qx = cx + q * ((mX(i) - cx) + (mX(k) - cx))
            qy = cy + q * ((mY(i) - cy) + (mY(k) - cy))
            swModel.SketchManager.Create3PointArc _
                mX(i) * IN_M, mY(i) * IN_M, 0#, _
                mX(k) * IN_M, mY(k) * IN_M, 0#, _
                qx * IN_M, qy * IN_M, 0#
        Else
            swModel.SketchManager.CreateLine _
                mX(i) * IN_M, mY(i) * IN_M, 0#, _
                mX(k) * IN_M, mY(k) * IN_M, 0#
        End If
    Next i
End Sub

' Corner that an arc of the outline belongs to
Private Function ArcSide(ByVal index As Long) As Long
    Dim side As Long
    Dim cx As Double
    Dim cy As Double

    For side = 1 To 4
        CornerPoint side, Setback() + TrayRelief / 2#, _
            Setback() + TrayRelief / 2#, cx, cy
        If Sqr((mX(index) - cx) ^ 2 + (mY(index) - cy) ^ 2) < _
            TrayRelief / 2# + 0.0001 Then ArcSide = side
    Next side
End Function

Private Sub SketchTrayHole(ByVal swModel As Object, ByVal h As Long)
    Dim d As Double
    Dim dMax As Double
    Dim sink As Double
    Dim c As Double
    Dim ux As Double
    Dim uy As Double
    Dim px(1 To 6) As Double
    Dim py(1 To 6) As Double
    Dim along As Variant
    Dim side As Variant
    Dim i As Long

    If Not LookupScrew(TrayHoleScrew(h), TrayHoleFit(h), _
        d, dMax, sink) Then Exit Sub

    If TraySlotLength(h) <= 0# Then
        swModel.SketchManager.CreateCircleByRadius _
            TrayHoleX(h) * IN_M, TrayHoleY(h) * IN_M, 0#, d / 2# * IN_M
        Exit Sub
    End If

    ux = 1#
    If TraySlotAlongY(h) Then
        ux = 0#
        uy = 1#
    End If
    c = (TraySlotLength(h) - d) / 2#
    along = Array(-c, c, c + d / 2#, c, -c, -c - d / 2#)
    side = Array(d / 2#, d / 2#, 0#, -d / 2#, -d / 2#, 0#)
    For i = 1 To 6
        px(i) = (TrayHoleX(h) + along(i - 1) * ux - _
            side(i - 1) * uy) * IN_M
        py(i) = (TrayHoleY(h) + along(i - 1) * uy + _
            side(i - 1) * ux) * IN_M
    Next i
    With swModel.SketchManager
        .CreateLine px(1), py(1), 0#, px(2), py(2), 0#
        .Create3PointArc px(2), py(2), 0#, px(4), py(4), 0#, _
            px(3), py(3), 0#
        .CreateLine px(4), py(4), 0#, px(5), py(5), 0#
        .Create3PointArc px(5), py(5), 0#, px(1), py(1), 0#, _
            px(6), py(6), 0#
    End With
End Sub

' ==========================================
' READ BACK
' ==========================================
Private Function TheBody(ByVal swModel As Object) As SldWorks.Body2
    Dim swPart As SldWorks.PartDoc
    Dim vBodies As Variant

    Set swPart = swModel
    vBodies = swPart.GetBodies2(0, False)
    If Not IsArray(vBodies) Then Exit Function
    If UBound(vBodies) <> LBound(vBodies) Then Exit Function
    Set TheBody = vBodies(LBound(vBodies))
End Function

' Lowest z of the body, inch
Private Function BodyLow(ByVal swModel As Object) As Double
    Dim swBody As SldWorks.Body2
    Dim x As Double
    Dim y As Double
    Dim z As Double

    Set swBody = TheBody(swModel)
    If swBody Is Nothing Then Exit Function
    If swBody.GetExtremePoint(0#, 0#, -1#, x, y, z) = False Then Exit Function
    BodyLow = z / IN_M
End Function

' Flat face of the base, on the inside or on the outside
Private Function BaseFace( _
    ByVal swModel As Object, _
    ByVal direction As Double) As Object

    Dim vFaces As Variant
    Dim vNormal As Variant
    Dim vPlane As Variant
    Dim swFace As Object
    Dim i As Long
    Dim z As Double

    z = mBaseZ
    If direction > 0# Then z = mBaseZ + BBThickness
    vFaces = BodyFaces(swModel)
    If Not IsArray(vFaces) Then Exit Function

    For i = LBound(vFaces) To UBound(vFaces)
        Set swFace = vFaces(i)
        If swFace.GetSurface.IsPlane Then
            vNormal = swFace.Normal
            If vNormal(2) * direction > 0.999 Then
                vPlane = swFace.GetSurface.PlaneParams
                If Abs(vPlane(5) / IN_M - z) < 0.0001 Then
                    Set BaseFace = swFace
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

Private Function BendsUp(ByVal swModel As Object) As Boolean
    Dim swBody As SldWorks.Body2

    Set swBody = TheBody(swModel)
    If swBody Is Nothing Then Exit Function
    BendsUp = (Abs(BodyLow(swModel) - mBaseZ) < 0.0001 And _
        BodySpan(swBody, 0#, 0#, 1#) > 2# * BBThickness)
End Function

' Outer face of a wall: its angle to the base, top, and
' its two ends along the side
Private Function MeasureWall( _
    ByVal swModel As Object, _
    ByVal side As Long, _
    ByRef angle As Double, _
    ByRef height As Double, _
    ByRef place As Double, _
    ByRef lowEnd As Double, _
    ByRef highEnd As Double) As Boolean

    Dim vFaces As Variant
    Dim vNormal As Variant
    Dim vEdges As Variant
    Dim vPoint As Variant
    Dim swFace As Object
    Dim swVertex As Object
    Dim nx As Double
    Dim ny As Double
    Dim along As Double
    Dim best As Double
    Dim reach As Double
    Dim vPlane As Variant
    Dim i As Long
    Dim k As Long
    Dim e As Long

    best = -1E+30
    nx = Choose(side, 0#, 1#, 0#, -1#)
    ny = Choose(side, -1#, 0#, 1#, 0#)
    vFaces = BodyFaces(swModel)
    If Not IsArray(vFaces) Then Exit Function

    For i = LBound(vFaces) To UBound(vFaces)
        Set swFace = vFaces(i)
        If swFace.GetSurface.IsPlane Then
            vNormal = swFace.Normal
            ' The outer wall is the outermost face that looks out
            If vNormal(0) * nx + vNormal(1) * ny > 0.99 Then
                vPlane = swFace.GetSurface.PlaneParams
                reach = vPlane(3) * nx + vPlane(4) * ny
                If reach > best Then
                    best = reach
                    height = -1E+30
                    lowEnd = 1E+30
                    highEnd = -1E+30
                    angle = 90# + Atn(vNormal(2) / _
                        (vNormal(0) * nx + vNormal(1) * ny)) * 180# / PI_N
                    vEdges = swFace.GetEdges
                    For k = LBound(vEdges) To UBound(vEdges)
                        For e = 0 To 1
                            If e = 0 Then
                                Set swVertex = vEdges(k).GetStartVertex
                            Else
                                Set swVertex = vEdges(k).GetEndVertex
                            End If
                            If Not swVertex Is Nothing Then
                                vPoint = swVertex.GetPoint
                                along = (Abs(ny) * vPoint(0) + _
                                    Abs(nx) * vPoint(1)) / IN_M
                                place = (Abs(nx) * vPoint(0) + _
                                    Abs(ny) * vPoint(1)) / IN_M
                                If vPoint(2) / IN_M - mBaseZ > height Then
                                    height = vPoint(2) / IN_M - mBaseZ
                                End If
                                If along < lowEnd Then lowEnd = along
                                If along > highEnd Then highEnd = along
                            End If
                        Next e
                    Next k
                    MeasureWall = True
                End If
            End If
        End If
    Next i
End Function

' Inside radius of a bend: the smallest round face that
' lies along this side
Private Function MeasureBendRadius( _
    ByVal swModel As Object, _
    ByVal side As Long) As Double

    Dim vFaces As Variant
    Dim vCyl As Variant
    Dim swFace As Object
    Dim i As Long
    Dim place As Double
    Dim wanted As Double

    MeasureBendRadius = -1#
    vFaces = BodyFaces(swModel)
    If Not IsArray(vFaces) Then Exit Function
    wanted = Setback()
    If side = 2 Then wanted = TrayLength - Setback()
    If side = 3 Then wanted = TrayWidth - Setback()

    For i = LBound(vFaces) To UBound(vFaces)
        Set swFace = vFaces(i)
        If swFace.GetSurface.IsCylinder Then
            vCyl = swFace.GetSurface.CylinderParams
            place = vCyl(1) / IN_M
            If side = 2 Or side = 4 Then place = vCyl(0) / IN_M
            If Abs(vCyl(IIf(side = 2 Or side = 4, 4, 3))) > 0.999 And _
                Abs(place - wanted) < 0.1 Then
                If MeasureBendRadius < 0# Or _
                    vCyl(6) / IN_M < MeasureBendRadius Then
                    MeasureBendRadius = vCyl(6) / IN_M
                End If
            End If
        End If
    Next i
End Function

' Round face through the base near a point
Private Function MeasureBaseRound( _
    ByVal swModel As Object, _
    ByVal nearX As Double, _
    ByVal nearY As Double, _
    ByRef dia As Double, _
    ByRef x As Double, _
    ByRef y As Double) As Boolean

    Dim vFaces As Variant
    Dim vCyl As Variant
    Dim swFace As Object
    Dim i As Long

    vFaces = BodyFaces(swModel)
    If Not IsArray(vFaces) Then Exit Function
    For i = LBound(vFaces) To UBound(vFaces)
        Set swFace = vFaces(i)
        If swFace.GetSurface.IsCylinder Then
            vCyl = swFace.GetSurface.CylinderParams
            If Abs(vCyl(5)) > 0.999 Then
                x = vCyl(0) / IN_M
                y = vCyl(1) / IN_M
                If Sqr((x - nearX) ^ 2 + (y - nearY) ^ 2) < 0.01 Then
                    dia = 2# * vCyl(6) / IN_M
                    MeasureBaseRound = True
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

Public Function ReadBackTray(ByVal swApp As Object) As Boolean
    Dim swModel As Object
    Dim swBody As SldWorks.Body2
    Dim swFeat As Object
    Dim swData As Object
    Dim side As Long
    Dim other As Long
    Dim h As Long
    Dim k As Long
    Dim ends As Long
    Dim x As Double
    Dim y As Double
    Dim cx As Double
    Dim cy As Double
    Dim dia As Double
    Dim d As Double
    Dim dMax As Double
    Dim sink As Double
    Dim c As Double
    Dim minX As Double
    Dim minY As Double
    Dim sizeX As Double
    Dim sizeY As Double
    Dim angle(1 To 4) As Double
    Dim height(1 To 4) As Double
    Dim place(1 To 4) As Double
    Dim lowEnd(1 To 4) As Double
    Dim highEnd(1 To 4) As Double
    Dim endA As Double
    Dim endB As Double
    Dim gap As Double
    Dim hx(1 To 2) As Double
    Dim hy(1 To 2) As Double
    Dim found As Boolean
    Dim flat As Boolean

    Set swModel = swApp.ActiveDoc
    ResetChecks

    Set swFeat = swModel.FirstFeature
    Do While Not swFeat Is Nothing
        If swFeat.GetTypeName2 = "SheetMetal" And Not found Then
            Set swData = swFeat.GetDefinition
            RecordCheck "thickness", BBThickness, swData.thickness / IN_M
            RecordCheck "inside_radius", BBRadius, swData.BendRadius / IN_M
            RecordCheck "k_factor", BBKFactor, _
                swData.GetCustomBendAllowance.KFactor
            found = True
        End If
        Set swFeat = swFeat.GetNextFeature
    Loop
    If Not found Then Exit Function

    Set swBody = TheBody(swModel)
    If swBody Is Nothing Then Exit Function
    RecordCheck "folded_length", TrayLength, BodySpan(swBody, 1#, 0#, 0#)
    RecordCheck "folded_width", TrayWidth, BodySpan(swBody, 0#, 1#, 0#)

    For side = 1 To 4
        TrayMeasFlange(side) = 0#
        If TrayFlange(side) > 0# Then
            If Not MeasureWall(swModel, side, angle(side), _
                height(side), place(side), lowEnd(side), _
                highEnd(side)) Then
                NoteFail "flange " & side & " not found in model"
                Exit Function
            End If
            TrayMeasFlange(side) = height(side)
            RecordCheck "flange_" & side & "_height", _
                TrayFlange(side), height(side)
            RecordCheck "bend_" & side & "_angle", 90#, angle(side)
            RecordCheck "bend_" & side & "_radius", _
                BBRadius, MeasureBendRadius(swModel, side)
        End If
    Next side

    TrayMeasGap = 0#
    For side = 1 To 4
        other = NextSide(side)
        If TrayFlange(side) > 0# And TrayFlange(other) > 0# Then
            ' Wall ends, measured from the outside of the
            ' neighbouring wall
            If side = 1 Or side = 2 Then
                endA = Abs(place(other) - highEnd(side))
            Else
                endA = Abs(lowEnd(side) - place(other))
            End If
            If side = 1 Or side = 4 Then
                endB = Abs(lowEnd(other) - place(side))
            Else
                endB = Abs(place(side) - highEnd(other))
            End If
            gap = Sqr((endA - BBThickness) ^ 2 + (endB - BBThickness) ^ 2)
            RecordCheck "corner_" & side & "_weld_gap", TrayGap, gap
            TrayMeasGap = gap

            CornerPoint side, Setback() + TrayRelief / 2#, _
                Setback() + TrayRelief / 2#, cx, cy
            If Not MeasureBaseRound(swModel, cx, cy, dia, x, y) Then
                NoteFail "relief at corner " & side & " not found"
                Exit Function
            End If
            RecordCheck "corner_" & side & "_relief_width", TrayRelief, dia
            RecordCheck "corner_" & side & "_relief_x", cx, x
            RecordCheck "corner_" & side & "_relief_y", cy, y
        End If
    Next side

    For h = 1 To TrayHoleCount
        If Not LookupScrew(TrayHoleScrew(h), TrayHoleFit(h), _
            d, dMax, sink) Then Exit Function
        ends = 1
        c = 0#
        If TraySlotLength(h) > 0# Then
            ends = 2
            c = (TraySlotLength(h) - d) / 2#
        End If
        For k = 1 To ends
            x = TrayHoleX(h)
            y = TrayHoleY(h)
            If TraySlotAlongY(h) Then
                y = y + (2 * k - 3) * c
            Else
                x = x + (2 * k - 3) * c
            End If
            If Not MeasureBaseRound(swModel, x, y, dia, _
                hx(k), hy(k)) Then
                NoteFail "hole " & h & " not found in model"
                Exit Function
            End If
        Next k
        If ends = 1 Then
            hx(2) = hx(1)
            hy(2) = hy(1)
            RecordCheck "hole_" & h & "_diameter", d, dia
        Else
            RecordCheck "hole_" & h & "_slot_width", d, dia
            RecordCheck "hole_" & h & "_slot_length", _
                TraySlotLength(h), _
                Sqr((hx(2) - hx(1)) ^ 2 + (hy(2) - hy(1)) ^ 2) + dia
        End If
        RecordCheck "hole_" & h & "_x", TrayHoleX(h), (hx(1) + hx(2)) / 2#
        RecordCheck "hole_" & h & "_y", TrayHoleY(h), (hy(1) + hy(2)) / 2#
    Next h

    TrayFlatSize minX, minY, sizeX, sizeY
    flat = FlattenPart(swApp)
    If flat Then
        Set swBody = TheBody(swModel)
        x = BodySpan(swBody, 1#, 0#, 0#)
        y = BodySpan(swBody, 0#, 1#, 0#)
        c = BodySpan(swBody, 0#, 0#, 1#)
    End If
    If Not RefoldPart(swApp) Then flat = False
    If Not flat Then
        NoteFail "flat size not measured"
        Exit Function
    End If
    RecordCheck "flat_length", sizeX, x
    RecordCheck "flat_width", sizeY, y
    RecordCheck "flat_thickness", BBThickness, c

    ReadBackTray = ChecksPassed()
End Function

' ==========================================
' FLAT PATTERN DXF
' ==========================================
' Finds the sheet in the DXF, seen from the open side, in
' one of four turned positions. bendNo tells which bend a
' line is, 0 for a cut line.
Public Function MatchTrayFlat( _
    ByRef kind() As String, _
    ByRef p() As Double, _
    ByVal n As Long, _
    ByRef bendNo() As Long) As Boolean

    Dim turn As Long
    Dim k As Long
    Dim c As Long
    Dim axis As Long
    Dim lo(1 To 2) As Double
    Dim hi(1 To 2) As Double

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

    For turn = 0 To 3
        If TrayFits(kind, p, n, bendNo, turn, lo, hi) Then
            MatchTrayFlat = True
            Exit Function
        End If
    Next turn
End Function

' Sheet position to DXF position, for one turned position
Private Sub Turned( _
    ByVal turn As Long, _
    ByRef lo() As Double, _
    ByRef hi() As Double, _
    ByVal x As Double, _
    ByVal y As Double, _
    ByRef u As Double, _
    ByRef v As Double)

    Dim minX As Double
    Dim minY As Double
    Dim sizeX As Double
    Dim sizeY As Double

    TrayFlatSize minX, minY, sizeX, sizeY
    x = x - minX
    y = y - minY
    Select Case turn
        Case 0: u = lo(1) + x: v = lo(2) + y
        Case 1: u = hi(1) - y: v = lo(2) + x
        Case 2: u = hi(1) - x: v = hi(2) - y
        Case 3: u = lo(1) + y: v = hi(2) - x
    End Select
End Sub

Private Function TrayFits( _
    ByRef kind() As String, _
    ByRef p() As Double, _
    ByVal n As Long, _
    ByRef bendNo() As Long, _
    ByVal turn As Long, _
    ByRef lo() As Double, _
    ByRef hi() As Double) As Boolean

    Dim side As Long
    Dim k As Long
    Dim h As Long
    Dim e As Long
    Dim ends As Long
    Dim x1 As Double
    Dim y1 As Double
    Dim x2 As Double
    Dim y2 As Double
    Dim u1 As Double
    Dim v1 As Double
    Dim u2 As Double
    Dim v2 As Double
    Dim d As Double
    Dim dMax As Double
    Dim sink As Double
    Dim c As Double
    Dim found As Boolean
    Dim shape As String

    For k = 1 To n
        bendNo(k) = 0
    Next k

    For side = 1 To 4
        If TrayFlange(side) > 0# Then
            TrayBendLine side, x1, y1, x2, y2
            Turned turn, lo, hi, x1, y1, u1, v1
            Turned turn, lo, hi, x2, y2, u2, v2
            found = False
            For k = 1 To n
                If kind(k) = "LINE" Then
                    If (Near(p(k, 1), p(k, 2), u1, v1) And _
                        Near(p(k, 3), p(k, 4), u2, v2)) Or _
                        (Near(p(k, 1), p(k, 2), u2, v2) And _
                        Near(p(k, 3), p(k, 4), u1, v1)) Then
                        bendNo(k) = side
                        found = True
                    End If
                End If
            Next k
            If Not found Then Exit Function
        End If
    Next side

    For h = 1 To TrayHoleCount
        If Not LookupScrew(TrayHoleScrew(h), TrayHoleFit(h), _
            d, dMax, sink) Then Exit Function
        ends = 1
        shape = "CIRCLE"
        c = 0#
        If TraySlotLength(h) > 0# Then
            ends = 2
            shape = "ARC"
            c = (TraySlotLength(h) - d) / 2#
        End If
        For e = 1 To ends
            x1 = TrayHoleX(h)
            y1 = TrayHoleY(h)
            If TraySlotAlongY(h) Then
                y1 = y1 + (2 * e - 3) * c
            Else
                x1 = x1 + (2 * e - 3) * c
            End If
            Turned turn, lo, hi, x1, y1, u1, v1
            found = False
            For k = 1 To n
                If kind(k) = shape Then
                    If Near(p(k, 1), p(k, 2), u1, v1) And _
                        Abs(p(k, 3) - d / 2#) < 0.0001 Then found = True
                End If
            Next k
            If Not found Then Exit Function
        Next e
    Next h
    TrayFits = True
End Function

Private Function Near( _
    ByVal x1 As Double, _
    ByVal y1 As Double, _
    ByVal x2 As Double, _
    ByVal y2 As Double) As Boolean

    Near = (Abs(x1 - x2) < 0.0001 And Abs(y1 - y2) < 0.0001)
End Function
