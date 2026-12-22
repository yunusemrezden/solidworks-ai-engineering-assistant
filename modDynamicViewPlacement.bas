Attribute VB_Name = "modDynamicViewPlacement"

Option Explicit

Public Sub PlaceDynamicViews( _
    ByVal swDrawing As Object, _
    ByVal modelPath As String, _
    ByRef result As SheetSelectionResult)

    Dim views(0 To 3) As Object
    Dim orientations As Variant

    Dim viewW(0 To 3) As Double
    Dim viewH(0 To 3) As Double

    Dim targetX(0 To 3) As Double
    Dim targetY(0 To 3) As Double

    Dim outline As Variant

    Dim sheetW As Double
    Dim sheetH As Double

    Dim leftLimit As Double
    Dim rightLimit As Double
    Dim bottomLimit As Double
    Dim topLimit As Double

    Dim usableW As Double
    Dim usableH As Double

    Dim leftColumnW As Double
    Dim rightColumnW As Double

    Dim upperRowH As Double
    Dim lowerRowH As Double

    Dim gapX As Double
    Dim gapY As Double

    Dim requiredW As Double
    Dim requiredH As Double

    Dim leftX As Double
    Dim rightX As Double
    Dim upperY As Double
    Dim lowerY As Double

    Dim i As Long
    Dim j As Long

    Dim a As Variant
    Dim b As Variant

    Dim report As String

    ' Convert sheet dimensions to API meters

    sheetW = result.WidthIn * 0.0254
    sheetH = result.HeightIn * 0.0254

    ' Reserve borders and title block

    leftLimit = 0.5 * 0.0254
    rightLimit = sheetW - 0.5 * 0.0254

    bottomLimit = 2.25 * 0.0254
    topLimit = sheetH - 0.5 * 0.0254

    usableW = rightLimit - leftLimit
    usableH = topLimit - bottomLimit

    gapX = 0.75 * 0.0254
    gapY = 0.75 * 0.0254

    orientations = Array( _
        "*Front", _
        "*Top", _
        "*Right", _
        "*Isometric")

    ' Create independent standard views

    For i = 0 To 3

        Set views(i) = _
            swDrawing.CreateDrawViewFromModelView3( _
            modelPath, _
            CStr(orientations(i)), _
            sheetW / 2#, _
            sheetH / 2#, _
            0#)

        If views(i) Is Nothing Then
            Err.Raise 5, , _
                "View creation failed: " & orientations(i)
        End If

        views(i).UseSheetScale = 1

    Next i

    swDrawing.ForceRebuild3 False

    ' Read actual view envelopes

    For i = 0 To 3

        outline = views(i).GetOutline

        viewW(i) = outline(2) - outline(0)
        viewH(i) = outline(3) - outline(1)

    Next i

    ' Calculate column and row dimensions

    leftColumnW = LargerValue(viewW(0), viewW(1))
    rightColumnW = LargerValue(viewW(2), viewW(3))

    lowerRowH = LargerValue(viewH(0), viewH(2))
    upperRowH = LargerValue(viewH(1), viewH(3))

    requiredW = leftColumnW + rightColumnW + gapX
    requiredH = lowerRowH + upperRowH + gapY

    If requiredW > usableW Or requiredH > usableH Then

        Err.Raise 5, , _
            "Actual drawing views do not fit."

    End If

    ' Distribute available space

    gapX = (usableW - leftColumnW - rightColumnW) / 3#
    gapY = (usableH - lowerRowH - upperRowH) / 3#

    leftX = leftLimit + gapX + leftColumnW / 2#

    rightX = leftLimit + _
        gapX * 2# + leftColumnW + rightColumnW / 2#

    lowerY = bottomLimit + gapY + lowerRowH / 2#

    upperY = bottomLimit + _
        gapY * 2# + lowerRowH + upperRowH / 2#

    ' Third-angle arrangement

    targetX(0) = leftX
    targetY(0) = lowerY

    targetX(1) = leftX
    targetY(1) = upperY

    targetX(2) = rightX
    targetY(2) = lowerY

    targetX(3) = rightX
    targetY(3) = upperY

    For i = 0 To 3

        SetDynamicViewPosition _
            views(i), targetX(i), targetY(i)

    Next i

    swDrawing.ForceRebuild3 False

    ' Verify final view boundaries

    For i = 0 To 3

        outline = views(i).GetOutline

        If outline(0) < leftLimit Or _
           outline(1) < bottomLimit Or _
           outline(2) > rightLimit Or _
           outline(3) > topLimit Then

            Err.Raise 5, , _
                "View outside safe area: " & orientations(i)

        End If

        If Abs(views(i).ScaleDecimal - _
               result.ScaleFactor) > 0.00001 Then

            Err.Raise 5, , _
                "View scale mismatch: " & orientations(i)

        End If

    Next i

    ' Check pairwise view envelope collisions

    For i = 0 To 2

        a = views(i).GetOutline

        For j = i + 1 To 3

            b = views(j).GetOutline

            If a(0) < b(2) And _
               a(2) > b(0) And _
               a(1) < b(3) And _
               a(3) > b(1) Then

                Err.Raise 5, , _
                    "View collision: " & _
                    orientations(i) & " / " & orientations(j)

            End If

        Next j

    Next i

    swDrawing.ViewZoomtofit2

    report = "DYNAMIC VIEW PLACEMENT" & vbCrLf
    report = report & vbCrLf

    report = report & "Sheet: " & _
        result.sheetName & vbCrLf

    report = report & "Scale: 1:" & _
        Format(1# / result.ScaleFactor, "0.##") & vbCrLf

    report = report & "Views created: 4" & vbCrLf
    report = report & vbCrLf

    report = report & "View boundaries: PASSED" & vbCrLf
    report = report & "Scale verification: PASSED" & vbCrLf
    report = report & "View collision check: PASSED" & vbCrLf
    report = report & "Reserved area check: PASSED"

    MsgBox report

End Sub

Private Sub SetDynamicViewPosition( _
    ByVal swView As Object, _
    ByVal X As Double, _
    ByVal Y As Double)

    Dim position As Variant
    Dim bounds As Variant

    Dim centerX As Double
    Dim centerY As Double

    position = swView.position
    bounds = swView.GetOutline

    centerX = (bounds(0) + bounds(2)) / 2#
    centerY = (bounds(1) + bounds(3)) / 2#

    position(0) = position(0) + X - centerX
    position(1) = position(1) + Y - centerY

    swView.position = position

End Sub

Private Function LargerValue( _
    ByVal a As Double, _
    ByVal b As Double) As Double

    If a > b Then
        LargerValue = a
    Else
        LargerValue = b
    End If

End Function


