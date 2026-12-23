Attribute VB_Name = "OTH_ivhideshow"
'{GP:6}
'{Ep:setHideshow}
'{Caption:反选隐藏}
'{ControlTipText:反选并隐藏结构树}
'{BackColor:}
'标题格式为 %Title <Caption/Text>
'%Title 显隐控制面板
'------控件清单--------------------------------------------------
' %UI @V Label lbL_1 显示 #228B22
' %UI @H Label lbL_2 /隐藏 #90A4AE
' %UI @V Label lbL_3 Product
' %UI @V Button ASMshow_allprd       all Prd #228B22
' %UI @V Button ASMhide_allprd       all Prd #90A4AE
' %UI @V Button Asmshow_selChild     sel #228B22
' %UI @V Button Asmshow_onlySelChild sel_only #228B22
' %UI Button AsmHide_allPlns         all_Pln #78909C
' %UI @V Button AsmHide_allaxis      all_Axis #90A4AE
' %UI @V Button AsmHide_allGS        all_Geo #90A4AE
' %UI @V Button Asmshow_allGS        all_Geo #228B22
' %UI Label lbL_5 Part
' %UI @V Button Prtshow_Skt          all_skt #228B22
' %UI @V Button PrtHide_Skt          all_skt #90A4AE
' %UI Button PrtShow_allGS           all_GEO #228B22
' %UI Button PrtHide_root_GS         all_GEO #90A4AE
' %UI Button PrtShow_selGS           Geo_sel #228B22
' %UI Button PrtShow_onlyselGS       Geo_selo #228B22
Option Explicit
Private mWD As Cls_DynaWD
Private Const mdlname As String = "OTH_ivhideshow"
Public Sub setHideshow()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    Set mWD = New Cls_DynaWD
    mWD.ShowToolbar mdlname
End Sub
Private Sub ExecuteSearchShow(ByVal sQuery As String, ByVal bIsVisible As Boolean, Optional ByVal targetObj As Object = Nothing)
    Dim sel As Selection: Set sel = CATIA.ActiveDocument.Selection
    Dim toShow As Long: toShow = IIf(bIsVisible, 0, 1)
    KCL.CatiaFreeze True
    CATIA.HSOSynchronized = True
    On Error Resume Next
    sel.Clear
    If Not targetObj Is Nothing Then
        sel.Add targetObj
        sel.Search sQuery & ",sel"
    Else
        sel.Search sQuery & ",all"
    End If
    If sel.Count2 > 0 Then
        sel.VisProperties.SetShow toShow
    End If
    sel.Clear
    On Error GoTo 0
    KCL.CatiaFreeze False
End Sub
' ==============================================================================
' Product 级控制
' ==============================================================================
Public Sub ASMshow_allprd_click()
    ExecuteSearchShow "CATProductSearch.Product.Visibility=Hidden", True
End Sub
Public Sub ASMhide_allprd_click()
    ExecuteSearchShow "CATProductSearch.Product.Visibility=Visible", False
End Sub
Public Sub AsmHide_allPlns_click()
    On Error Resume Next
    If KCL.checkDocType("ProductDocument") Then
        CATIA.ActiveDocument.Product.ApplyWorkMode 3
    End If
    On Error GoTo 0
    ExecuteSearchShow "CATPrtSearch.Plane", False
    ExecuteSearchShow "((CATPrtSearch.Plane + CATPrtSearch.Surface) & (Name='*平面*' + Name='*plane*'))", False
End Sub
Public Sub AsmHide_allaxis_click()
    On Error Resume Next
    If KCL.checkDocType("ProductDocument") Then
        CATIA.ActiveDocument.Product.ApplyWorkMode 3
    End If
    On Error GoTo 0
    ExecuteSearchShow "CATPrtSearch.AxisSystem", False
End Sub
Public Sub AsmHide_allGS_click()
    ExecuteSearchShow "CATPrtSearch.OpenBodyFeature", False
End Sub
Public Sub Asmshow_allGS_click()
    ExecuteSearchShow "CATPrtSearch.OpenBodyFeature", True
End Sub
Public Sub Asmshow_selChild_click()
    Dim vSaved As Variant
    vSaved = GetSavedSelection()
    If Not IsArray(vSaved) Then Exit Sub
    KCL.CatiaFreeze True
    CATIA.HSOSynchronized = True
    On Error GoTo Cleanup
    Dim sel As Selection: Set sel = CATIA.ActiveDocument.Selection
    ShowWithParents sel, vSaved
    sel.Clear
    Dim i As Long
    For i = LBound(vSaved) To UBound(vSaved)
        sel.Add vSaved(i)
    Next i
    sel.Search "CATProductSearch.Product,sel"
    If sel.Count2 > 0 Then sel.VisProperties.SetShow 0
    sel.Clear
Cleanup:
    KCL.CatiaFreeze False
End Sub
Public Sub Asmshow_onlySelChild_click()
    Dim vSaved As Variant
    vSaved = GetSavedSelection()
    If Not IsArray(vSaved) Then Exit Sub
    KCL.CatiaFreeze True
    CATIA.HSOSynchronized = True
    On Error GoTo Cleanup
    Dim sel As Selection: Set sel = CATIA.ActiveDocument.Selection
    sel.Clear
    sel.Search "CATProductSearch.Product,all"
    If sel.Count2 > 0 Then sel.VisProperties.SetShow 1
    sel.Clear
    ShowWithParents sel, vSaved
    sel.Clear
    Dim i As Long
    For i = LBound(vSaved) To UBound(vSaved)
        sel.Add vSaved(i)
    Next i
    sel.Search "CATProductSearch.Product,sel"
    If sel.Count2 > 0 Then sel.VisProperties.SetShow 0
    sel.Clear
Cleanup:
    KCL.CatiaFreeze False
End Sub
Private Sub ShowWithParents(ByVal sel As Selection, ByVal vSaved As Variant)
    Dim i As Long, parentPrd As Object
    sel.Clear
    For i = LBound(vSaved) To UBound(vSaved)
        sel.Add vSaved(i)
        Set parentPrd = vSaved(i).Parent
        Do While Not parentPrd Is Nothing
            If parentPrd Is parentPrd.Parent Then Exit Do
            If TypeName(parentPrd) = "Product" Then sel.Add parentPrd
            If TypeName(parentPrd) = "Document" Or TypeName(parentPrd) = "ProductDocument" Then Exit Do
            Set parentPrd = parentPrd.Parent
        Loop
    Next i
    If sel.Count2 > 0 Then sel.VisProperties.SetShow 0
    sel.Clear
End Sub
' ==============================================================================
' Part 级控制
' ==============================================================================
Public Sub PrtHide_root_GS_click()
    Dim oprt As part
    On Error Resume Next
    Set oprt = KCL.get_workPartDoc.part
    On Error GoTo 0
    If oprt Is Nothing Then Exit Sub
    KCL.CatiaFreeze True
    CATIA.HSOSynchronized = True
    Dim sel As Selection: Set sel = CATIA.ActiveDocument.Selection
    sel.Clear
    Dim itm As Object
    For Each itm In oprt.HybridBodies
        sel.Add itm
    Next itm
    If sel.Count2 > 0 Then sel.VisProperties.SetShow 1
    sel.Clear
    KCL.CatiaFreeze False
End Sub
Public Sub PrtShow_allGS_click()
    Dim oprt As part
    On Error Resume Next
    Set oprt = KCL.get_workPartDoc.part
    On Error GoTo 0
    If oprt Is Nothing Then Exit Sub
    ExecuteSearchShow "CATPrtSearch.OpenBodyFeature", True, oprt
End Sub
Public Sub PrtHide_Skt_click()
    Dim oprt As part
    On Error Resume Next
    Set oprt = KCL.get_workPartDoc.part
    On Error GoTo 0
    If oprt Is Nothing Then Exit Sub
    ExecuteSearchShow "CATPrtSearch.Sketch", False, oprt
End Sub
Public Sub Prtshow_Skt_click()
    Dim oprt As part
    On Error Resume Next
    Set oprt = KCL.get_workPartDoc.part
    On Error GoTo 0
    If oprt Is Nothing Then Exit Sub
    ExecuteSearchShow "CATPrtSearch.Sketch", True, oprt
End Sub
Public Sub PrtShow_selGS_click()
    Dim vSaved As Variant
    vSaved = GetSavedSelection()
    If Not IsArray(vSaved) Then Exit Sub
    KCL.CatiaFreeze True
    CATIA.HSOSynchronized = True
    On Error GoTo Cleanup
    Dim mlst As Object: Set mlst = KCL.Initlst
    Dim i As Long
    For i = LBound(vSaved) To UBound(vSaved)
        recurGEO2lst vSaved(i), mlst
    Next i
    Dim sel As Selection: Set sel = CATIA.ActiveDocument.Selection
    sel.Clear
    Dim itm As Variant
    For Each itm In mlst
        sel.Add itm
    Next itm
    If sel.Count2 > 0 Then sel.VisProperties.SetShow 0
    sel.Clear
Cleanup:
    KCL.CatiaFreeze False
End Sub
Public Sub PrtShow_onlyselGS_Click()
    Dim selArray As Variant
    selArray = GetSavedSelection()
    If Not IsArray(selArray) Then Exit Sub
    Dim oprt As part
    On Error Resume Next
    Set oprt = KCL.get_workPartDoc.part
    On Error GoTo 0
    If oprt Is Nothing Then Exit Sub
    Dim sel As Selection: Set sel = CATIA.ActiveDocument.Selection
    KCL.CatiaFreeze True
    CATIA.HSOSynchronized = True
    On Error GoTo Cleanup
    ' 1. 隐藏当前零件下的所有几何图形集
    sel.Clear
    sel.Add oprt
    sel.Search "CATPrtSearch.OpenBodyFeature,sel"
    If sel.Count2 > 0 Then sel.VisProperties.SetShow 1
    sel.Clear
    ' 2. 分别收集父级路径上的 GEO 与选中项及其子级
    Dim parentLst As Object: Set parentLst = KCL.Initlst
    Dim childLst As Object: Set childLst = KCL.Initlst
    Dim i As Long, currObj As Object
    On Error Resume Next
    For i = LBound(selArray) To UBound(selArray)
        childLst.Add selArray(i)
        Set currObj = selArray(i).Parent
        Do While Not currObj Is Nothing
            If currObj Is currObj.Parent Then Exit Do
            If TypeName(currObj) = "HybridBodies" Or TypeName(currObj) = "HybridBody" Then
                parentLst.Add currObj
            End If
            If TypeName(currObj) = "Part" Then Exit Do
            Set currObj = currObj.Parent
        Loop
        recurGEO2lst selArray(i), childLst
    Next i
    On Error GoTo Cleanup
    ' 3. 先恢复所有父级几何图形集显示
    Dim itm As Variant
    sel.Clear
    For Each itm In parentLst
        If Not itm Is Nothing Then sel.Add itm
    Next itm
    If sel.Count2 > 0 Then sel.VisProperties.SetShow 0
    sel.Clear
    ' 4. 再恢复选中的几何图形集及内部子特征显示
    For Each itm In childLst
        If Not itm Is Nothing Then sel.Add itm
    Next itm
    If sel.Count2 > 0 Then sel.VisProperties.SetShow 0
    sel.Clear
Cleanup:
    KCL.CatiaFreeze False
End Sub
' ==============================================================================
' 内部辅助函数
' ==============================================================================
Private Function GetSavedSelection() As Variant
    Dim sel As Selection: Set sel = CATIA.ActiveDocument.Selection
    If sel.Count2 = 0 Then Exit Function
    Dim i As Long
    Dim oselArray() As Object
    ReDim oselArray(sel.Count2 - 1)
    For i = 1 To sel.Count2
        Set oselArray(i - 1) = sel.Item2(i).Value
    Next i
    sel.Clear
    GetSavedSelection = oselArray
End Function
Private Sub recurGEO2lst(ByVal gs As Object, Optional ByRef lst As Object)
    If lst Is Nothing Then Set lst = KCL.Initlst
    lst.Add gs
    On Error Resume Next
    Dim shape As Object, skt As Object, itm As Object
    For Each shape In gs.HybridShapes
        lst.Add shape
    Next shape
    For Each skt In gs.HybridSketches
        lst.Add skt
    Next skt
    If gs.HybridBodies.count <> 0 Then
        For Each itm In gs.HybridBodies
            recurGEO2lst itm, lst
        Next itm
    End If
    On Error GoTo 0
End Sub
