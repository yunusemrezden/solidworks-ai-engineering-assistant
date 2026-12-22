Attribute VB_Name = "modMain"
Option Explicit
Public Sub main()
    Dim choice As String
    On Error GoTo Failed
    choice = InputBox("1 Build plate" & vbCrLf & _
        "2 Add holes" & vbCrLf & "3 Create drawing" & vbCrLf & _
        "4 Layout (ANSI A test only)" & vbCrLf & _
        "5 Analyze geometry" & vbCrLf & "6 Linear dimensions" & vbCrLf & _
        "7 Diameter and thickness" & vbCrLf & "8 Read circles" & vbCrLf & _
        "9 Horizontal ordinate" & vbCrLf & "10 Vertical ordinate" & vbCrLf & _
        "11 Precision" & vbCrLf & "12 Layout diagnostics", "AI Engineering Core V0.9")
    Select Case choice
        Case "1": BuildPlate
        Case "2": BuildHoles
        Case "3": BuildDrawing
        Case "4": ApplyTestScale: PositionViews
        Case "5": AnalyzeGeometry
        Case "6": LinearDimensions
        Case "7": DiameterThickness
        Case "8": ReadCircles
        Case "9": HorizontalOrdinate
        Case "10": VerticalOrdinate
        Case "11": DocumentPrecision: DimensionPrecision
        Case "12": InspectLayout
        Case "": Exit Sub
        Case Else: MsgBox "Invalid choice."
    End Select
    Exit Sub
Failed:
    MsgBox "Core error " & Err.Number & ": " & Err.Description
End Sub
Private Sub ApplyTestScale()
    Dim app As Object, doc As Object, sh As Object, v As Object
    Dim w As Double, h As Double
    Set app = Application.SldWorks
    Set doc = app.ActiveDoc
    If doc Is Nothing Then Err.Raise 5, , "Open test drawing first."
    If doc.GetType <> 3 Then Err.Raise 5, , "Drawing required."
    Set sh = doc.GetCurrentSheet
    sh.GetSize w, h
    If Abs(w - 0.2794) > 0.0001 Or Abs(h - 0.2159) > 0.0001 Then Err.Raise 5, , "ANSI A landscape required."
    sh.SetScale 1, 2, True, True
    Set v = doc.GetFirstView
    Set v = v.GetNextView
    Do While Not v Is Nothing
        v.UseSheetScale = 1
        Set v = v.GetNextView
    Loop
    doc.ForceRebuild3 False
End Sub
