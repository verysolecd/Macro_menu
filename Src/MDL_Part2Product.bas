Attribute VB_Name = "MDL_Part2Product"

'{Gp:4}
'{Ep:prt2Prd}
'{Caption:零件转产品}
'{ControlTipText:此按钮将多实体零件转化为产品，每个独立元素生成一个子零件}
'{BackColor:}
Option Explicit

Private Const mdlname As String = "MDL_Part2Product"

Public Sub prt2Prd()
    If Not CanExecute("PartDocument") Then Exit Sub
    Dim BaseDoc As PartDocument: Set BaseDoc = CATIA.ActiveDocument
    Dim pt As part: Set pt = BaseDoc.part
    
    Dim LeafItems As Collection: Set LeafItems = Get_LeafItemLst(pt)
    Dim msg As String
    If LeafItems Is Nothing Then
        msg = "没有可复制的元素！"
        MsgBox msg, vbOKOnly + vbExclamation
        Exit Sub
    End If
    
    msg = LeafItems.count & " 个可复制的元素。" & vbNewLine & _
          "请指定粘贴的类型" & vbNewLine & vbNewLine & _
          "是 : 带链接的结果(As Result With Link)" & vbNewLine & _
          "否 : 作为结果(As Result)" & vbNewLine & _
          "取消 : 宏中止"
          
    Dim PasteType As String
    Select Case MsgBox(msg, vbQuestion + vbYesNoCancel)
        Case vbYes
            PasteType = "CATPrtResult"
        Case vbNo
            PasteType = "CATPrtResultWithOutLink"
        Case Else
            Exit Sub
    End Select
    
    Dim BaseScene As Variant: BaseScene = GetScene3D(GetViewPnt3D())
    Dim TopDoc As ProductDocument: Set TopDoc = CATIA.Documents.Add("Product")
    On Error Resume Next
    TopDoc.Product.partNumber = "transform_" & KCL.ReplaceSpcChar(BaseDoc.Product.partNumber)
    On Error GoTo 0
    
    Call ToProduct(TopDoc, LeafItems, PasteType)
    
    Call UpdateScene(BaseScene)
    TopDoc.Product.Update
    MsgBox "完成！共生成 " & LeafItems.count & " 个零件。", vbInformation
End Sub

Private Sub ToProduct(ByVal TopDoc As ProductDocument, _
                      ByVal LeafItems As Collection, _
                      ByVal PasteType As String)
    Dim TopSel As Selection
    Set TopSel = TopDoc.Selection
    Dim BaseSel As Selection
    Set BaseSel = KCL.GetParent_Of_T(LeafItems(1), "PartDocument").Selection
    Dim prods As Products
    Set prods = TopDoc.Product.Products
    Dim itm As AnyObject
    Dim TgtDoc As PartDocument
    
    ' 仅用于统计同名次数，确保同名 Body 也能各自生成独立零件而不发生 PartNumber 冲突
    Dim NameCountDic As Object: Set NameCountDic = KCL.InitDic(vbTextCompare)
    Dim cleanName As String
    Dim finalPtNum As String
    Dim cnt As Long
    
    Call CatiaFreeze(True)
    On Error GoTo Cleanup
    
    For Each itm In LeafItems
        cleanName = KCL.ReplaceSpcChar(itm.Name)
        If cleanName = "" Then cleanName = "Part_Item"
        
        If NameCountDic.Exists(cleanName) Then
            cnt = NameCountDic.item(cleanName) + 1
            NameCountDic.item(cleanName) = cnt
            finalPtNum = cleanName & "_" & cnt
        Else
            NameCountDic.Add cleanName, 1
            finalPtNum = cleanName
        End If
        
        ' 每一个元素均无条件创建新的独立子零件
        Set TgtDoc = Init_Part(prods, finalPtNum)
        
        Call Preparing_Copy(BaseSel, itm)
        With BaseSel
            .Copy
            .Clear
        End With
        With TopSel
            .Clear
            .Add TgtDoc.part
            .PasteSpecial PasteType
            .Clear
        End With
    Next
    
Cleanup:
    Dim errNum As Long: errNum = Err.Number
    Dim errDesc As String: errDesc = Err.Description
    On Error Resume Next
    If Not BaseSel Is Nothing Then BaseSel.Clear
    If Not TopSel Is Nothing Then TopSel.Clear
    Call CatiaFreeze(False)
    If errNum <> 0 Then
        MsgBox "执行异常 (" & errNum & ")：" & errDesc, vbCritical
    End If
End Sub

Private Sub Preparing_Copy(ByVal sel As Selection, ByVal itm As AnyObject)
    sel.Clear
    If TypeName(itm) = "Body" Then
        sel.Add itm
        Exit Sub
    End If
    Dim ShpsLst As Collection: Set ShpsLst = New Collection
    ShpsLst.Add itm.HybridShapes
    Select Case TypeName(itm)
        Case "HybridBody"
            Set ShpsLst = Get_All_HbShapes(itm, ShpsLst)
        Case "OrderedGeometricalSet"
            Set ShpsLst = Get_All_OdrGeoSetShapes(itm, ShpsLst)
    End Select
    Dim shps As HybridShapes, shp As HybridShape
    For Each shps In ShpsLst
        For Each shp In shps
            sel.Add shp
        Next
    Next
End Sub

Private Function Get_All_OdrGeoSetShapes(ByVal OdrGeoSet As OrderedGeometricalSet, _
                                         ByVal lst As Collection) As Collection
    Dim child As OrderedGeometricalSet
    For Each child In OdrGeoSet.OrderedGeometricalSets
        lst.Add child.HybridShapes
        If child.OrderedGeometricalSets.count > 0 Then
            Set lst = Get_All_OdrGeoSetShapes(child, lst)
        End If
    Next
    Set Get_All_OdrGeoSetShapes = lst
End Function

Private Function Get_All_HbShapes(ByVal Hbdy As HybridBody, _
                                  ByVal lst As Collection) As Collection
    Dim child As HybridBody
    For Each child In Hbdy.HybridBodies
        lst.Add child.HybridShapes
        If child.HybridBodies.count > 0 Then
            Set lst = Get_All_HbShapes(child, lst)
        End If
    Next
    Set Get_All_HbShapes = lst
End Function

Private Function Get_LeafItemLst(ByVal pt As part) As Collection
    Set Get_LeafItemLst = Nothing
    Dim sel As Selection: Set sel = pt.Parent.Selection
    Dim TmpLst As Collection: Set TmpLst = New Collection
    Dim i As Long
    Dim filter As String
    filter = "(CATPrtSearch.BodyFeature.Visibility=Shown " & _
            "+ CATPrtSearch.OpenBodyFeature.Visibility=Shown" & _
            "+ CATPrtSearch.MMOrderedGeometricalSet.Visibility=Shown),sel"
    CATIA.HSOSynchronized = False
    With sel
        .Clear
        .Add pt
        .Search filter
        For i = 1 To .Count2
            TmpLst.Add .item(i).Value
        Next
        .Clear
    End With
    CATIA.HSOSynchronized = True
    If TmpLst.count < 1 Then Exit Function
    Dim LeafHBdys As Object: Set LeafHBdys = KCL.InitDic()
    Dim Hbdy As AnyObject
    For Each Hbdy In pt.HybridBodies
        LeafHBdys.Add Hbdy, 0
    Next
    For Each Hbdy In pt.OrderedGeometricalSets
        LeafHBdys.Add Hbdy, 0
    Next
    Dim itm As AnyObject
    Dim lst As Collection: Set lst = New Collection
    For Each itm In TmpLst
        Select Case TypeName(itm)
            Case "Body"
                If Is_LeafBody(itm) Then lst.Add itm
            Case Else
                If Is_LeafHybridBody(itm, LeafHBdys) Then lst.Add itm
        End Select
    Next
    If lst.count < 1 Then Exit Function
    Set Get_LeafItemLst = lst
End Function

Private Function Is_LeafBody(ByVal bdy As body) As Boolean
    Is_LeafBody = (bdy.InBooleanOperation = False And bdy.shapes.count > 0)
End Function

Private Function Is_LeafHybridBody(ByVal Hbdy As AnyObject, _
                                   ByVal dic As Object) As Boolean
    Is_LeafHybridBody = False
    If Not dic.Exists(Hbdy) Then Exit Function
    CATIA.HSOSynchronized = False
    Dim sel As Selection
    Set sel = KCL.GetParent_Of_T(Hbdy, "PartDocument").Selection
    Dim cnt As Long
    With sel
        .Clear
        .Add Hbdy
        .Search "Visibility=Shown,sel"
        cnt = .Count2
        .Clear
    End With
    CATIA.HSOSynchronized = True
    If cnt > 1 Then Is_LeafHybridBody = True
End Function

Private Function Init_Part(ByVal prods As Variant, _
                           ByVal PtNum As String) As PartDocument
    Dim prod As Product
    On Error Resume Next
        Set prod = prods.AddNewComponent("Part", PtNum)
    On Error GoTo 0
    Set Init_Part = prods.item(prods.count).ReferenceProduct.Parent
End Function

' =========================================================================
' 屏幕刷新、树同步与弹窗冻结控制
' =========================================================================
Private Sub CatiaFreeze(Optional ByVal ison As Boolean = True)
    On Error Resume Next
    If ison = True Then
        If CATIA.RefreshDisplay = True Then
            CATIA.DisplayFileAlerts = False
            CATIA.RefreshDisplay = False
            CATIA.HSOSynchronized = False
        End If
    Else
        CATIA.DisplayFileAlerts = True
        CATIA.RefreshDisplay = True
        CATIA.HSOSynchronized = True
        If Not CATIA.ActiveWindow Is Nothing Then
            If Not CATIA.ActiveWindow.ActiveViewer Is Nothing Then
                CATIA.ActiveWindow.ActiveViewer.Update
            End If
        End If
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub UpdateScene(ByVal Scene As Variant)
    On Error Resume Next
    Dim viewer As Viewer3D: Set viewer = CATIA.ActiveWindow.ActiveViewer
    Dim VPnt3D As Variant
    Set VPnt3D = viewer.Viewpoint3D
    Dim ary As Variant
    ary = GetRangeAry(Scene, 0, 2)
    Call VPnt3D.PutOrigin(ary)
    ary = GetRangeAry(Scene, 3, 5)
    Call VPnt3D.PutSightDirection(ary)
    ary = GetRangeAry(Scene, 6, 8)
    Call VPnt3D.PutUpDirection(ary)
    VPnt3D.FieldOfView = Scene(9)
    VPnt3D.FocusDistance = Scene(10)
    Call viewer.Update
    Err.Clear
    On Error GoTo 0
End Sub

Private Function GetScene3D(ViewPnt3D As Viewpoint3D) As Variant
    Dim vp As Variant: Set vp = ViewPnt3D
    Dim origin(2) As Variant: Call vp.GetOrigin(origin)
    Dim sight(2) As Variant: Call vp.GetSightDirection(sight)
    GetScene3D = KCL.JoinAry(origin, sight)
    Dim up(2) As Variant: Call vp.GetUpDirection(up)
    GetScene3D = KCL.JoinAry(GetScene3D, up)
    Dim FieldOfView(0) As Variant: FieldOfView(0) = vp.FieldOfView
    GetScene3D = KCL.JoinAry(GetScene3D, FieldOfView)
    Dim FocusDist(0) As Variant: FocusDist(0) = vp.FocusDistance
    GetScene3D = KCL.JoinAry(GetScene3D, FocusDist)
End Function

Private Function GetViewPnt3D() As Viewpoint3D
    Set GetViewPnt3D = CATIA.ActiveWindow.ActiveViewer.Viewpoint3D
End Function


