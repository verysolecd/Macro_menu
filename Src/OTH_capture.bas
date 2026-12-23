Attribute VB_Name = "OTH_capture"
'{GP:6}
'{Ep:CaptureTopath}
'{Caption:截图到文件夹}
'{ControlTipText:遍历产品并截图到文件夹}
'{BackColor:16744703}
Option Explicit
' ==============================================================================
' Module: OTH_capture
' Description: Captures screenshots of CATIA products recursively.
' ==============================================================================
Private Type CaptureSettings
    BackgroundColor As Variant
    FocusFactor As Double
    ViewDirection As Variant
    RenderingMode As Integer
    AspectHeightRatio As Double
    ResolutionWidth As Long
End Type
Private Const DEFAULT_FOCUS_FACTOR As Double = 0.75
Private Const mdlname As String = "OTH_capture"
Private m_Settings As CaptureSettings
Private m_ProcessedPN As Object
Private m_FirstImagePath As String
' ==============================================================================
' Public Entry Point
' ==============================================================================
Public Sub CaptureTopath()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    CATIA.StartCommand ("* iso")
    Dim response As VbMsgBoxResult
    response = MsgBox("如要截图，请等待ISO视角调整完毕后点击确认", vbYesNo + vbExclamation, "确认截图")
    If response <> vbYes Then Exit Sub
    CapPrd CATIA.ActiveDocument.Product
    If m_FirstImagePath <> "" Then
        KCL.SmartOPenPath KCL.ofParentPath(m_FirstImagePath)
    End If
End Sub
' ==============================================================================
' Core Execution Logic
' ==============================================================================
Public Sub CapPrd(ByVal oprd As Object)
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    If oprd Is Nothing Then Exit Sub
    On Error GoTo ErrorHandler
    InitializeSettings
    CATIA.StartCommand ("Compass")
    KCL.CatiaFreeze True
    oprd.ApplyWorkMode 3
    SetCAPDisplay
    Set m_ProcessedPN = KCL.InitDic
    Dim tempPath As String
    tempPath = KCL.GetPath(KCL.getVbaDir & "\oTemp")
    KCL.ClearDir tempPath
    g_Picpath = tempPath
    CaptureRecursive oprd, tempPath
    Set m_ProcessedPN = Nothing
    RecoverDisplay
    CATIA.StartCommand ("Compass")
    KCL.CatiaFreeze False
    Exit Sub
ErrorHandler:
    Dim errDesc As String: errDesc = Err.Description
    On Error Resume Next
    Set m_ProcessedPN = Nothing
    RecoverDisplay
    CATIA.StartCommand ("Compass")
    KCL.CatiaFreeze False
    On Error GoTo 0
    MsgBox "Error in CapPrd: " & errDesc, vbCritical, mdlname
End Sub
Private Sub CaptureRecursive(ByVal targetPrd As Object, ByVal folderPath As String)
    Dim viewer As viewer: Set viewer = CATIA.ActiveWindow.ActiveViewer
    Dim partNumber As String: partNumber = targetPrd.partNumber
    If Not m_ProcessedPN.Exists(partNumber) Then
        Dim imgFile As String
        imgFile = folderPath & "\" & KCL.ReplaceSpcChar(partNumber) & ".jpg"
        viewer.Reframe
        viewer.Viewpoint3D.FocusDistance = viewer.Viewpoint3D.FocusDistance * m_Settings.FocusFactor
        viewer.Update
        viewer.CaptureToFile 5, imgFile
        If m_FirstImagePath = "" Then m_FirstImagePath = imgFile
        m_ProcessedPN.Add partNumber, 1
    End If
    Dim children As Products: Set children = targetPrd.Products
    Dim cnt As Long: cnt = children.count
    If cnt = 0 Then Exit Sub
    Dim sel As Selection: Set sel = CATIA.ActiveDocument.Selection
    Dim visp As VisPropertySet: Set visp = sel.VisProperties
    ' 记录每个子节点的初始显隐状态（0=Shown, 1=Hidden），避免把原本隐藏的辅助件强制显示
    Dim origShow() As Long
    ReDim origShow(1 To cnt)
    Dim i As Long, showState As CatVisPropertyShow
    sel.Clear
    For i = 1 To cnt
        sel.Clear
        sel.Add children.item(i)
        showState = catVisPropertyShowAttr
        visp.GetShow showState
        origShow(i) = IIf(showState = catVisPropertyNoShowAttr, 1, 0)
    Next i
    ' 批量隐藏所有子节点
    sel.Clear
    For i = 1 To cnt
        sel.Add children.item(i)
    Next i
    visp.SetShow 1
    sel.Clear
    ' 逐个恢复原本可见的子节点并递归截图
    For i = 1 To cnt
        If origShow(i) = 0 Then
            Dim child As Product: Set child = children.item(i)
            sel.Add child
            visp.SetShow 0
            sel.Clear
            CaptureRecursive child, folderPath
            sel.Add child
            visp.SetShow 1
            sel.Clear
        End If
    Next i
    ' 精准还原遍历前的原始显隐状态
    sel.Clear
    For i = 1 To cnt
        If origShow(i) = 0 Then
            sel.Add children.item(i)
        End If
    Next i
    If sel.count > 0 Then visp.SetShow 0
    sel.Clear
End Sub
Private Sub InitializeSettings()
    With m_Settings
        .BackgroundColor = Array(1, 1, 1)
        .FocusFactor = DEFAULT_FOCUS_FACTOR
        .ViewDirection = Array(-1, -1, -1)
        .RenderingMode = 1
        .AspectHeightRatio = 0.5625
        .ResolutionWidth = 1920
    End With
    m_FirstImagePath = ""
End Sub
Private Sub SetCAPDisplay()
    With CATIA.ActiveWindow
        .WindowState = 0
        .Width = m_Settings.ResolutionWidth
        .Height = .Width * m_Settings.AspectHeightRatio
        .Layout = 1
    End With
    Dim oViewer: Set oViewer = CATIA.ActiveWindow.ActiveViewer
    With oViewer
        .RenderingMode = m_Settings.RenderingMode
        .Viewpoint3D.PutSightDirection m_Settings.ViewDirection
        .Reframe
        .Viewpoint3D.FocusDistance = .Viewpoint3D.FocusDistance * m_Settings.FocusFactor
        .PutBackgroundColor m_Settings.BackgroundColor
    End With
End Sub
Private Sub RecoverDisplay()
    On Error Resume Next
    CATIA.ActiveWindow.Layout = 2
    Dim oViewer: Set oViewer = CATIA.ActiveWindow.ActiveViewer
    oViewer.PutBackgroundColor Array(0.2, 0.2, 0.4)
    oViewer.Reframe
    On Error GoTo 0
End Sub
