Attribute VB_Name = "modBuildHoles"

Option Explicit

Dim swApp As Object
Dim swModel As Object
Dim swFeat As Object
Dim swSketchMgr As Object
Dim swSeg As Object
Dim X As Variant
Dim Y As Variant

Public Sub BuildHoles()

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc

    If swModel Is Nothing Then
        MsgBox "Open the base plate first."
        Exit Sub
    End If

    If swModel.GetType <> 1 Then
        MsgBox "Please open a part document."
        Exit Sub
    End If

    swModel.ClearSelection2 True

    If Not swModel.Extension.SelectByID2( _
        "Front Plane", "PLANE", _
        0, 0, 0, False, 0, Nothing, 0) Then

        MsgBox "Front Plane not found."
        Exit Sub

    End If

    Set swSketchMgr = swModel.SketchManager

    swSketchMgr.InsertSketch True

    For Each X In Array(-0.08, 0.08)
        For Each Y In Array(-0.03, 0.03)

            Set swSeg = swSketchMgr.CreateCircleByRadius( _
                CDbl(X), CDbl(Y), 0, 0.006)

        Next Y
    Next X

    swSketchMgr.InsertSketch True

    Set swFeat = swModel.FeatureManager.FeatureCut3( _
        True, False, True, 1, 0, _
        0.01, 0.01, _
        False, False, False, False, _
        0, 0, False, False, _
        False, False, False, _
        True, True, True, True, _
        False, 0, 0, False)

    If swFeat Is Nothing Then
        MsgBox "Cut operation failed."
        Exit Sub
    End If

    swFeat.Name = "AI_Mounting_Holes"

    swModel.ClearSelection2 True
    swModel.ForceRebuild3 False
    swModel.ShowNamedView2 "*Isometric", 7
    swModel.ViewZoomtofit2

    MsgBox "AI TEST 002 - SUCCESS!"

End Sub


