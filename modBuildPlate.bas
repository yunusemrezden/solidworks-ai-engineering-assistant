Attribute VB_Name = "modBuildPlate"

Option Explicit

Dim swApp As Object
Dim swModel As Object
Dim swFeature As Object
Dim swSketch As Variant

Public Sub BuildPlate()

    Set swApp = Application.SldWorks
    Set swModel = swApp.NewPart

    If swModel Is Nothing Then
        MsgBox "Part creation failed."
        Exit Sub
    End If

    If Not swModel.Extension.SelectByID2( _
        "Front Plane", "PLANE", _
        0, 0, 0, False, 0, Nothing, 0) Then

        MsgBox "Front Plane not found."
        Exit Sub

    End If

    swModel.SketchManager.InsertSketch True

    swSketch = swModel.SketchManager.CreateCenterRectangle( _
    0, 0, 0, 0.1, 0.05, 0)

    swModel.SketchManager.InsertSketch True

    Set swFeature = swModel.FeatureManager.FeatureExtrusion2( _
        True, False, False, 0, 0, _
        0.01, 0, False, False, False, False, _
        0, 0, False, False, False, False, _
        True, True, True, 0, 0, False)

    If swFeature Is Nothing Then
        MsgBox "Extrusion failed."
        Exit Sub
    End If

    swFeature.Name = "AI_Base_Plate"

    swModel.ClearSelection2 True
    swModel.ShowNamedView2 "*Isometric", 7
    swModel.ViewZoomtofit2

    MsgBox "AI TEST 001 - SUCCESS!"

End Sub


