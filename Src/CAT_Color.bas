'{GP:7}
'{Ep:swbcgColor}
'{Caption:背景颜色}
'{ControlTipText:一键切换白底截图模式与默认工作背景}
'{BackColor:}

Option Explicit

Private Const mdlname As String = "CAT_Color"

Sub swbcgColor()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then GoTo Cleanup
    On Error GoTo ErrHandler

    Dim oWindow As Object: Set oWindow = CATIA.ActiveWindow
    Dim oViewer As Object: Set oViewer = oWindow.ActiveViewer

    Dim curColor(2) As Variant
    oViewer.GetBackgroundColor curColor

    Dim btnCaption As String
    ' 判断当前是否为纯白背景 (1, 1, 1)
    If curColor(0) = 1 And curColor(1) = 1 And curColor(2) = 1 Then
        ' 恢复默认深蓝灰背景 + 显示结构树
        oViewer.PutBackgroundColor Array(0.2, 0.2, 0.4)
        oWindow.Layout = catWindowSpecsAndGeom
        btnCaption = "背景(默认)"
    Else
        ' 切换纯白截图背景 + 隐藏结构树
        oViewer.PutBackgroundColor Array(1, 1, 1)
        oWindow.Layout = catWindowGeomOnly
        btnCaption = "背景(纯白)"
    End If

    oViewer.Update

    If Not g_Btn Is Nothing Then
        g_Btn.Caption = btnCaption
    End If

Cleanup:
    Set g_Btn = Nothing
    Exit Sub

ErrHandler:
    MsgBox "切换背景颜色失败：" & Err.Description, vbExclamation, "提示"
    Resume Cleanup
End Sub
