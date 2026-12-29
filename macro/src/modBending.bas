Attribute VB_Name = "modBending"
Option Explicit

' ==========================================
' MATERIAL, WEIGHT AND PRESS BRAKE ESTIMATE V1.0
'
' Air bending rules of thumb, not shop data:
' - the inside radius follows the die opening
' - tons = 575 x T x T / die / 12 x length x factor,
'   factor 1 is mild steel with 60 ksi tensile strength
' - the sheet must reach the die shoulders until the
'   end of the bend
' - springback in degrees for a 90 degree bend, low:
'   radius / thickness / 2.1 x material factor, high:
'   radius / thickness x the upper value from a table.
'   Other angles in proportion.
' A warning does not stop the build. It tells the
' engineer what to look at.
' ==========================================

Private Const PI_N As Double = 3.14159265358979

' Common die openings, inch. Replace with your own.
Private Const DIES As String = "0.25,0.3125,0.375,0.5,0.625," & _
    "0.75,1,1.25,1.5,2,2.5,3,4,5,6"
Private Const MIN_DIE_FACTOR As Double = 6#
Private Const RADIUS_BAND As Double = 0.25

Public BBMaterial As String

' General tolerances, 0 if the spec gives none
Public BBTolLinear As Double
Public BBTolAngle As Double

' Read back, inch and pound
Public BBMeasVolume As Double
Public BBMeasCut As Double

' Density lb/in3, radius as a part of the die opening,
' tonnage factor. False if the material is not known.
Public Function LookupMaterial( _
    ByVal name As String, _
    ByRef density As Double, _
    ByRef radiusPart As Double, _
    ByRef factor As Double) As Boolean

    LookupMaterial = True
    Select Case name
        Case "A36"
            density = 0.284: radiusPart = 0.16: factor = 1#
        Case "304"
            density = 0.289: radiusPart = 0.21: factor = 1.4
        Case "5052-H32"
            density = 0.097: radiusPart = 0.12: factor = 0.55
        Case Else
            LookupMaterial = False
    End Select
End Function

Public Function MaterialKnown() As Boolean
    Dim a As Double
    Dim b As Double
    Dim c As Double

    MaterialKnown = LookupMaterial(BBMaterial, a, b, c)
End Function

Public Function PartWeight() As Double
    Dim density As Double
    Dim b As Double
    Dim c As Double

    If LookupMaterial(BBMaterial, density, b, c) Then
        PartWeight = density * BBMeasVolume
    End If
End Function

' ==========================================
' EXPECTED VOLUME AND CUT LENGTH
' ==========================================
Public Function ExpectedVolume() As Double
    Dim i As Long
    Dim area As Double
    Dim volume As Double
    Dim d As Double
    Dim dMax As Double
    Dim sink As Double

    For i = 1 To BBLegCount
        area = area + (StraightEnd(i) - StraightStart(i)) * BBThickness
    Next i
    For i = 1 To BBLegCount - 1
        area = area + Abs(BBBend(i)) * PI_N / 180# * _
            (BBRadius + BBThickness / 2#) * BBThickness
    Next i
    volume = area * BBWidth

    For i = 1 To BBHoleCount
        If LookupScrew(BBHoleScrew(i), BBHoleFit(i), d, dMax, sink) Then
            volume = volume - PI_N / 4# * d * d * BBThickness
            If BBSlotLength(i) > 0# Then
                volume = volume - d * (BBSlotLength(i) - d) * BBThickness
            ElseIf BBHoleSunk(i) Then
                volume = volume - PI_N * SinkDepth(i) * _
                    ((sink * sink + sink * d + d * d) / 12# - d * d / 4#)
            End If
        End If
    Next i
    ExpectedVolume = volume
End Function

Public Function ExpectedCutLength() As Double
    Dim i As Long
    Dim total As Double
    Dim d As Double
    Dim dMax As Double
    Dim sink As Double

    total = 2# * (ExpectedFlatLength() + BBWidth)
    For i = 1 To BBHoleCount
        If LookupScrew(BBHoleScrew(i), BBHoleFit(i), d, dMax, sink) Then
            total = total + PI_N * d
            If BBSlotLength(i) > 0# Then
                total = total + 2# * (BBSlotLength(i) - d)
            End If
        End If
    Next i
    ExpectedCutLength = total
End Function

' Volume of the finished part, inch3
Public Function MeasureVolume(ByVal swApp As Object) As Boolean
    Dim swPart As SldWorks.PartDoc
    Dim swBody As SldWorks.Body2
    Dim vBodies As Variant
    Dim vMass As Variant

    BBMeasVolume = 0#
    Set swPart = swApp.ActiveDoc
    vBodies = swPart.GetBodies2(0, False)
    If Not IsArray(vBodies) Then Exit Function
    If UBound(vBodies) <> LBound(vBodies) Then Exit Function
    Set swBody = vBodies(LBound(vBodies))
    vMass = swBody.GetMassProperties(1#)
    If Not IsArray(vMass) Then Exit Function

    BBMeasVolume = vMass(3) / 0.0254 ^ 3
    If TrayActive Then
        RecordCheck "volume", TrayVolume(), BBMeasVolume
    Else
        RecordCheck "volume", ExpectedVolume(), BBMeasVolume
    End If
    MeasureVolume = True
End Function

' ==========================================
' PRESS BRAKE ESTIMATE
' ==========================================
' Die opening closest to the one that gives the radius
Public Function DieOpening() As Double
    Dim a As Double
    Dim part As Double
    Dim c As Double
    Dim v As Variant
    Dim i As Long
    Dim die As Double
    Dim best As Double

    If Not LookupMaterial(BBMaterial, a, part, c) Then Exit Function
    v = Split(DIES, ",")
    best = 1E+30
    For i = 0 To UBound(v)
        die = Val(v(i))
        If die >= MIN_DIE_FACTOR * BBThickness - 0.000001 Then
            If Abs(die - BBRadius / part) < best - 0.000001 Then
                best = Abs(die - BBRadius / part)
                DieOpening = die
            End If
        End If
    Next i
End Function

Public Function AirBendRadius() As Double
    Dim a As Double
    Dim part As Double
    Dim c As Double

    If LookupMaterial(BBMaterial, a, part, c) Then
        AirBendRadius = part * DieOpening()
    End If
End Function

Public Function BendTons() As Double
    Dim a As Double
    Dim b As Double
    Dim factor As Double

    If DieOpening() <= 0# Then Exit Function
    If LookupMaterial(BBMaterial, a, b, factor) Then
        BendTons = 575# * BBThickness ^ 2 / DieOpening() / 12# * _
            BBWidth * factor
    End If
End Function

' Springback of a bend, degrees. Published values differ,
' so this is a range and not one number.
Public Function SpringbackLow(ByVal bendIndex As Long) As Double
    Dim factor As Double

    Select Case BBMaterial
        Case "A36": factor = 1#
        Case "304": factor = 3.5
        Case "5052-H32": factor = 3#
    End Select
    SpringbackLow = AirBendRadius() / BBThickness / 2.1 * factor * _
        Abs(BBBend(bendIndex)) / 90#
End Function

Public Function SpringbackHigh(ByVal bendIndex As Long) As Double
    Dim top As Double

    Select Case BBMaterial
        Case "A36": top = 1#
        Case "304": top = 3#
        Case "5052-H32": top = 2#
    End Select
    SpringbackHigh = AirBendRadius() / BBThickness * top * _
        Abs(BBBend(bendIndex)) / 90#
End Function

' First angle to try: the middle of the springback range
Public Function BendTarget(ByVal bendIndex As Long) As Double
    BendTarget = Abs(BBBend(bendIndex)) + (SpringbackLow(bendIndex) + _
        SpringbackHigh(bendIndex)) / 2#
End Function

' Outside length that the die needs, from the corner
Public Function NeededLeg(ByVal bendIndex As Long) As Double
    NeededLeg = DieOpening() / 2# / _
        Cos(Abs(BBBend(bendIndex)) / 2# * PI_N / 180#)
End Function

' Shorter outside length beside a bend, up to the sheet
' end or to the start of the next bend
Public Function AvailableLeg(ByVal bendIndex As Long) As Double
    Dim before As Double
    Dim after As Double

    before = BBLeg(bendIndex) - StraightStart(bendIndex)
    after = StraightEnd(bendIndex + 1)
    AvailableLeg = before
    If after < before Then AvailableLeg = after
    If BBBend(bendIndex) < 0# Then
        AvailableLeg = AvailableLeg + BBThickness * _
            Tan(Abs(BBBend(bendIndex)) / 2# * PI_N / 180#)
    End If
End Function

' Warnings, one per line, "" if there are none
Public Function BendWarnings() As String
    Dim i As Long
    Dim h As Long
    Dim reach As Double
    Dim d As Double
    Dim dMax As Double
    Dim sink As Double
    Dim text As String

    If Not MaterialKnown() Then Exit Function
    If DieOpening() <= 0# Then
        BendWarnings = "No die in the list is wide enough" & vbCrLf
        Exit Function
    End If

    If Abs(AirBendRadius() - BBRadius) > RADIUS_BAND * BBRadius Then
        text = text & "Radius: air bending gives about " & _
            Format(AirBendRadius(), "0.000") & " instead of " & _
            Format(BBRadius, "0.000") & vbCrLf
    End If

    For i = 1 To BBLegCount - 1
        If AvailableLeg(i) < NeededLeg(i) - 0.000001 Then
            text = text & "Bend " & i & ": leg is " & _
                Format(AvailableLeg(i), "0.000") & _
                " outside and the die needs " & _
                Format(NeededLeg(i), "0.000") & vbCrLf
        End If
        If Abs(BBBend(i)) > 90.0001 Then
            text = text & "Bend " & i & _
                ": more than 90 degrees needs acute tooling" & vbCrLf
        End If

        For h = 1 To BBHoleCount
            If LookupScrew(BBHoleScrew(h), BBHoleFit(h), _
                d, dMax, sink) Then
                reach = d / 2#
                If BBHoleSunk(h) Then reach = sink / 2#
                If BBSlotLength(h) > 0# And Not BBSlotAcross(h) Then
                    reach = BBSlotLength(h) / 2#
                End If
                If Abs(FlatAlong(h) - BendLineAlong(i)) - reach < _
                    DieOpening() / 2# - 0.000001 Then
                    text = text & "Bend " & i & ": hole " & h & _
                        " lies over the die opening and may deform" & _
                        vbCrLf
                End If
            End If
        Next h
    Next i
    BendWarnings = text
End Function
