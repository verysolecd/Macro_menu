Attribute VB_Name = "MDL_BdyDel"
'{GP:4}
'{Ep:delwithBody}
'{Caption:实体处理}
'{ControlTipText:实体复制、重心创建与批量删除}
'{BackColor:}

'%Title 实体批量处理
' %UI @H CheckBox chk_bysel    按选中实体筛选(同体积) [False]
' %UI @V Button   btn_copy     复制实体
' %UI @H Button   btn_COG      创建实体重心
' %UI @V Button   btn_delbysel 删除同体积实体
' %UI @H Button   btn_delrecur 删除实体(含子级)

Option Explicit

Private m_Doc        As Document
Private m_workPrtDoc As PartDocument
Private m_prt        As part
Private m_Sel        As Selection
Private m_HSF        As HybridShapeFactory
Private m_Bds        As bodies
Private mWD          As Cls_DynaWD

Private Const type_vol As String = "volume"
Private Const mdlname  As String = "MDL_BdyDel"

Sub delwithBody()
    If Not initVar() Then Exit Sub
    Set mWD = New Cls_DynaWD
    mWD.ShowToolbar mdlname
End Sub

' === 独立按钮回调 ===
Sub btn_COG_click()
    If Not initVar() Then Exit Sub
    Dim picklst As Object: Set picklst = ResolveTargetBodies(getBysel())
    If picklst Is Nothing Or picklst.count = 0 Then Exit Sub
    CreateCOGby picklst
End Sub

Sub btn_copy_click()
    If Not initVar() Then Exit Sub
    Dim picklst As Object: Set picklst = ResolveTargetBodies(getBysel())
    If picklst Is Nothing Or picklst.count = 0 Then Exit Sub
    Dim itm As Object
    m_Sel.Clear
    For Each itm In picklst
        m_Sel.Add itm
    Next itm
    m_Sel.Copy
    MsgBox "已复制 " & picklst.count & " 个实体到剪贴板。", vbInformation, "完成"
End Sub

Sub btn_delbysel_click()
    If Not initVar() Then Exit Sub
    Dim picklst As Object: Set picklst = ResolveTargetBodies(True)
    If picklst Is Nothing Or picklst.count = 0 Then Exit Sub
    If MsgBox("将删除 " & picklst.count & " 个同体积实体，确认？", vbYesNo + vbExclamation, "确认删除") <> vbYes Then Exit Sub
    delinlst picklst
End Sub

Sub btn_delrecur_click()
    If Not initVar() Then Exit Sub
    Dim bdysel As Object: Set bdysel = GetSingleSelectedBody()
    If bdysel Is Nothing Then Exit Sub

    Dim visited As Object: Set visited = KCL.InitDic()
    Dim del_lst As Object: Set del_lst = recurBD2lst(bdysel, visited)
    If del_lst Is Nothing Or del_lst.count = 0 Then Exit Sub
    If MsgBox("将删除 " & del_lst.count & " 个实体(含子级)，确认？", vbYesNo + vbExclamation, "确认删除") <> vbYes Then Exit Sub
    delinlst del_lst
End Sub

' === 核心筛选与辅助逻辑 ===
Private Function getBysel() As Boolean
    getBysel = False
    If mWD Is Nothing Then Exit Function
    Dim chk As Object: Set chk = mWD.GetCtrlbyname("chk_bysel")
    If Not chk Is Nothing Then getBysel = CBool(chk.Value)
End Function

Private Function GetSingleSelectedBody() As Object
    Set GetSingleSelectedBody = Nothing
    If m_Sel.Count2 = 1 Then
        If LCase$(TypeName(m_Sel.Item2(1).Value)) = "body" Then
            Set GetSingleSelectedBody = m_Sel.Item2(1).Value
            Exit Function
        End If
    End If
    Set GetSingleSelectedBody = KCL.SelectItem("请选择目标实体 (Body)", "Body")
End Function

Private Function ResolveTargetBodies(ByVal filterByVol As Boolean) As Object
    Set ResolveTargetBodies = Nothing
    Dim targetVol As Double: targetVol = 0

    If filterByVol Then
        Dim bdysel As Object: Set bdysel = GetSingleSelectedBody()
        If bdysel Is Nothing Then Exit Function
        Dim meas As Object: Set meas = KCL.GetMeas(bdysel)
        If meas Is Nothing Then Exit Function
        targetVol = Round(meas.Volume * 1000000000#, 4)
    End If

    Dim mlst As Object: Set mlst = getBdyLst()
    Set ResolveTargetBodies = getpicklst(mlst, IIf(filterByVol, type_vol, ""), targetVol)
End Function

Private Function getBdyLst() As Object
    Set getBdyLst = KCL.Initlst()
    Dim i As Long, itm As body
    For i = 1 To m_Bds.count
        Set itm = m_Bds.item(i)
        If itm.shapes.count <> 0 And itm.InBooleanOperation = False Then
            getBdyLst.Add itm
        End If
    Next i
End Function

Private Function getpicklst(ByVal mlst As Object, Optional ByVal iType As String = "", Optional ByVal flValue As Double = 0) As Object
    Set getpicklst = KCL.Initlst()
    Dim oMeas As Object, itmValue As Double, itm As Object
    For Each itm In mlst
        If itm.shapes.count <> 0 And itm.InBooleanOperation = False Then
            If iType = type_vol Then
                Set oMeas = KCL.GetMeas(itm)
                If Not oMeas Is Nothing Then
                    itmValue = Round(oMeas.Volume * 1000000000#, 4)
                    If Abs(itmValue - flValue) <= 0.0003 Then getpicklst.Add itm
                End If
            Else
                getpicklst.Add itm
            End If
        End If
    Next itm
End Function

' === 高性能批量创建重心点 ===
Private Sub CreateCOGby(ByVal lst As Object)
    On Error GoTo ErrHandler
    KCL.CatiaFreeze True

    Dim m_hB As HybridBody: Set m_hB = m_prt.HybridBodies.Add()
    m_hB.Name = "cog_bodies"

    Dim coord(2) As Double
    Dim itm As Object, pt As HybridShapePointCoord
    Dim okCnt As Long: okCnt = 0

    For Each itm In lst
        Set pt = Nothing
        If GetBodyCOG(itm, coord) Then
            Set pt = m_HSF.AddNewPointCoord(coord(0), coord(1), coord(2))
            If Not pt Is Nothing Then
                m_hB.AppendHybridShape pt
                okCnt = okCnt + 1
            End If
        End If
    Next itm

    m_prt.Update
    KCL.CatiaFreeze False
    MsgBox "重心点创建完成！共生成 " & okCnt & " 个点（位于 cog_bodies 几何集）。", vbInformation, "完成"
    Exit Sub

ErrHandler:
    KCL.CatiaFreeze False
    MsgBox "创建重心点失败：" & Err.Description, vbCritical, "错误"
End Sub

Private Function GetBodyCOG(ByVal oBody As body, ByRef arrCoord() As Double) As Boolean
    GetBodyCOG = False
    On Error Resume Next
    Dim oMeas As Object: Set oMeas = KCL.GetMeas(oBody)
    If oMeas Is Nothing Then Exit Function
    oMeas.GetCOG arrCoord
    GetBodyCOG = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

' === 带去重保护的递归收集子级实体 ===
Private Function recurBD2lst(ByVal bd As body, ByRef visited As Object, Optional ByRef lst As Object = Nothing) As Object
    If lst Is Nothing Then Set lst = KCL.Initlst()
    Dim key As String: key = KCL.GetInternalName(bd)
    If visited.Exists(key) Then
        Set recurBD2lst = lst
        Exit Function
    End If
    visited(key) = 1
    lst.Add bd

    Dim i As Long, subBd As Object
    If bd.shapes.count <> 0 Then
        For i = 1 To bd.shapes.count
            On Error Resume Next
            Set subBd = Nothing
            Set subBd = bd.shapes.item(i).body
            Err.Clear
            On Error GoTo 0
            If Not subBd Is Nothing Then
                If LCase$(TypeName(subBd)) = "body" Then
                    recurBD2lst subBd, visited, lst
                End If
            End If
        Next i
    End If
    Set recurBD2lst = lst
End Function

Private Sub delinlst(ByVal lst As Object)
    Dim isel As Selection: Set isel = CATIA.ActiveDocument.Selection
    isel.Clear
    KCL.CatiaFreeze True
    On Error Resume Next
    Dim itm As Object
    For Each itm In lst
        isel.Add itm
    Next itm
    If isel.Count2 > 0 Then isel.Delete
    isel.Clear
    Err.Clear
    On Error GoTo 0
    KCL.CatiaFreeze False
End Sub

Private Function initVar() As Boolean
    initVar = False
    On Error GoTo ErrHandler
    If Not KCL.existWkPrt(m_Doc, m_workPrtDoc, m_prt, m_Sel) Then Exit Function
    Set m_HSF = m_prt.HybridShapeFactory
    Set m_Bds = m_prt.bodies
    initVar = True
    Exit Function
ErrHandler:
    MsgBox "初始化失败：" & Err.Description, vbExclamation
    Err.Clear
End Function

