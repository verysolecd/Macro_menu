'{GP:4}
'{Ep:BatchCreateSpotWeld_GSD}
'{Caption:批量焊点(几何集)}
'{ControlTipText:提取选中集直属点及含pos子集点，基于(0,0,0)母球平移生成联动焊点球}
'{BackColor:}

'%Title 批量生成焊点 (几何集平移联动版)
' %UI Label    lbl_r       焊点球半径 (mm):
' %UI TextBox  txt_radius  3.5
' %UI CheckBox chk_hidePt  生成后自动隐藏原始点 [False]
' %UI Button   btnOK       生成焊点
' %UI Button   btncancel   取消

Option Explicit

Private m_Doc        As Document
Private m_workPrtDoc As PartDocument
Private m_prt        As part
Private m_sel        As Selection
Private m_HSF        As Object
Private m_spa        As Object

Private Const mdlname As String = "MDL_BatchSpotWeld_GSD"

Public Sub BatchCreateSpotWeld_GSD()
    If Not KCL.existWkPrt(m_Doc, m_workPrtDoc, m_prt, m_sel) Then Exit Sub
    On Error GoTo ErrHandler

    ' 1. 读取配置弹窗
    Dim res As Object: Set res = KCL.new_spWD(mdlname).Results
    If res("btn_clicked") <> "btnOK" Then Exit Sub

    Dim weldRadius As Double
    If Not IsNumeric(res("txt_radius")) Or val(res("txt_radius")) <= 0 Then
        MsgBox "请输入大于 0 的有效焊点球半径！", vbExclamation, "参数错误"
        Exit Sub
    End If
    weldRadius = CDbl(res("txt_radius"))
    Dim hideOrigPt As Boolean: hideOrigPt = CBool(res("chk_hidePt"))

    ' 2. 选择源几何图形集
    Dim rootHB As HybridBody: Set rootHB = GetTargetHybridBody()
    If rootHB Is Nothing Then Exit Sub

    Set m_HSF = m_prt.HybridShapeFactory
    Set m_spa = m_workPrtDoc.GetWorkbench("SPAWorkbench")

    ' 3. 100% 忠诚复用 MDL_pt2Hb 链路提取：rootHB 直属点 + 含 "pos" 子集的点
    Dim oPosHB As HybridBody
    Set oPosHB = ExtractValidPointsByPt2Hb(rootHB, hideOrigPt)

    If oPosHB Is Nothing Then
        MsgBox "在【" & rootHB.Name & "】及其包含 ""pos"" 的子几何集中未提取到任何点！", vbInformation, "提示"
        Exit Sub
    End If

    Dim ptCount As Long: ptCount = oPosHB.HybridShapes.count

    ' 4. 在 (0,0,0) 创建母曲面球，并通过 AddNewTranslate 点到点平移生成所有联动焊点球
    BuildOriginTranslateWelds rootHB, oPosHB, weldRadius

    m_prt.Update

    MsgBox "几何集焊点生成完成！" & vbCrLf & _
           "有效焊点数：" & ptCount & " 个（半径 " & weldRadius & " mm）" & vbCrLf & _
           "提示：修改隐藏母球 SpotWeld_Master_000 半径可全局更新所有焊点大小。", vbInformation, "执行完成"
    Exit Sub

ErrHandler:
    MsgBox "批量生成焊点时发生异常：" & Err.Description, vbCritical, "错误"
End Sub

Private Function GetTargetHybridBody() As HybridBody
    Set GetTargetHybridBody = Nothing
    If m_sel.Count2 = 1 Then
        If TypeName(m_sel.Item2(1).Value) = "HybridBody" Then
            Set GetTargetHybridBody = m_sel.Item2(1).Value
            m_sel.Clear
            Exit Function
        End If
    End If
    Dim filter(0) As Variant: filter(0) = "HybridBody"
    Dim picked As Object
    Set picked = KCL.SelectItem("请选择目标几何图形集", filter)
    If Not picked Is Nothing Then Set GetTargetHybridBody = picked
End Function

' =============================================================================
' 核心提取调度：保证不触碰非 pos 子集，对每个目标集原汁原味执行 MDL_pt2Hb 代码
' =============================================================================
Private Function ExtractValidPointsByPt2Hb(ByVal rootHB As HybridBody, ByVal hideOrigPt As Boolean) As HybridBody
    Set ExtractValidPointsByPt2Hb = Nothing

    ' 收集所有包含 "pos" 的子几何图形集
    Dim posSets As Object: Set posSets = KCL.Initlst()
    CollectPosSetsRecursive rootHB, posSets

    ' 创建最终存放提取点的子集
    Dim oResultHB As HybridBody: Set oResultHB = rootHB.HybridBodies.Add()
    oResultHB.Name = "Weld_Pos_Points"

    Dim usedCoords As Object: Set usedCoords = KCL.InitDic(vbTextCompare)
    Dim ptIdx As Long: ptIdx = 1

    ' 1. 提取 rootHB 自身的直属特征（若 rootHB 带有子集，先用临时纯直属集隔离，避免把非 pos 子集一起复制走）
    If rootHB.HybridShapes.count > 0 Then
        Dim tmpDirectHB As HybridBody: Set tmpDirectHB = m_prt.HybridBodies.Add()
        tmpDirectHB.Name = "_tmp_direct_holder"
        Dim sIdx As Long
        m_sel.Clear
        For sIdx = 1 To rootHB.HybridShapes.count
            m_sel.Add rootHB.HybridShapes.item(sIdx)
        Next sIdx
        m_sel.Copy
        If hideOrigPt Then m_sel.VisProperties.SetShow 1
        m_sel.Clear

        m_sel.Add tmpDirectHB
        m_sel.PasteSpecial "CATPrtResultWithOutLink"

        m_sel.Clear
        m_prt.Update

        RunOriginalPt2HbOnSet tmpDirectHB, oResultHB, usedCoords, ptIdx

        m_sel.Clear
        m_sel.Add tmpDirectHB
        m_sel.Delete
        m_sel.Clear
    End If

    ' 2. 对每一个名称包含 "pos" 的子几何图形集，直接原汁原味整集调用 MDL_pt2Hb 提取
    Dim posHB As HybridBody
    For Each posHB In posSets
        RunOriginalPt2HbOnSet posHB, oResultHB, usedCoords, ptIdx
        If hideOrigPt And posHB.HybridShapes.count > 0 Then
            Dim pIdx As Long
            m_sel.Clear
            For pIdx = 1 To posHB.HybridShapes.count
                m_sel.Add posHB.HybridShapes.item(pIdx)
            Next pIdx
            m_sel.VisProperties.SetShow 1
            m_sel.Clear
        End If
    Next posHB

    If oResultHB.HybridShapes.count = 0 Then
        m_sel.Clear
        m_sel.Add oResultHB
        m_sel.Delete
        m_sel.Clear
        Exit Function
    End If

    Set ExtractValidPointsByPt2Hb = oResultHB
End Function

Private Sub CollectPosSetsRecursive(ByVal parentHB As HybridBody, ByRef posSets As Object)
    Dim subHBs As HybridBodies: Set subHBs = parentHB.HybridBodies
    Dim i As Long, childHB As HybridBody
    For i = 1 To subHBs.count
        Set childHB = subHBs.item(i)
        If childHB.Name <> "Weld_Pos_Points" And Left$(childHB.Name, 4) <> "_tmp" Then
            If InStr(1, childHB.Name, "pos", vbTextCompare) > 0 Then
                posSets.Add childHB
            End If
            CollectPosSetsRecursive childHB, posSets
        End If
    Next i
End Sub

' --- 100% 忠诚复刻 MDL_pt2Hb 原版整集复制 + Search ".Point,sel" + AddNewPointDatum ---
Private Sub RunOriginalPt2HbOnSet(ByVal sourceHB As HybridBody, _
                                  ByVal oTargetHb As HybridBody, _
                                  ByRef usedCoords As Object, _
                                  ByRef ptIdx As Long)
    Dim osel As Selection: Set osel = CATIA.ActiveDocument.Selection
    Dim oTempHb As HybridBody
    Set oTempHb = m_prt.HybridBodies.Add()
    oTempHb.Name = "_temp"

    osel.Clear
    osel.Add sourceHB
    osel.Copy                          ' 复制整个源图形集

    osel.Clear
    osel.Add oTempHb
    osel.PasteSpecial "CATPrtResultWithOutLink"  ' 粘贴为无链接结果 -> 阵列被展开
    osel.Clear
    m_prt.Update

    osel.Clear
    osel.Add oTempHb
    osel.Search ".Point,sel"

    Dim j As Long, coord(2) As Double, cKey As String
    For j = 1 To osel.count
        On Error Resume Next
        Dim oref As Reference
        Set oref = m_prt.CreateReferenceFromObject(osel.item(j).Value)
        If Not oref Is Nothing Then
            Dim oPt As Object
            Set oPt = m_HSF.AddNewPointDatum(oref)
            oTargetHb.AppendHybridShape oPt
            oPt.Compute
            If TryGetPointCoord(oPt, coord) Then
                cKey = Format$(coord(0), "0.00") & "_" & Format$(coord(1), "0.00") & "_" & Format$(coord(2), "0.00")
                If Not usedCoords.Exists(cKey) Then
                    usedCoords.Add cKey, 1
                    oPt.Name = "pt_" & ptIdx
                    ptIdx = ptIdx + 1
                Else
                    ' 坐标重复的冗余点直接删除
                    Dim tmpSel As Selection: Set tmpSel = CATIA.ActiveDocument.Selection
                    tmpSel.Clear
                    tmpSel.Add oPt
                    tmpSel.Delete
                    tmpSel.Clear
                End If
            End If
        End If
        Set oref = Nothing
        Err.Clear
        On Error GoTo 0
    Next j
    osel.Clear

    osel.Add oTempHb
    osel.Delete
    osel.Clear
    m_prt.Update
End Sub

' --- 在 (0,0,0) 生成母曲面球，并用 AddNewTranslate 点到点平移生成所有联动焊点球 ---
Private Sub BuildOriginTranslateWelds(ByVal targetHB As HybridBody, _
                                      ByVal oPosHB As HybridBody, _
                                      ByVal radius As Double)
    Dim ptOrigin As Object
    Set ptOrigin = m_HSF.AddNewPointCoord(0#, 0#, 0#)
    ptOrigin.Name = "Origin_000"
    oPosHB.AppendHybridShape ptOrigin
    ptOrigin.Compute

    Dim refOrigin As Object: Set refOrigin = m_prt.CreateReferenceFromObject(ptOrigin)
    Dim masterSphere As Object
    Set masterSphere = m_HSF.AddNewSphere(refOrigin, Nothing, radius, -90#, 90#, 0#, 360#)
    masterSphere.Limitation = 1
    masterSphere.Name = "SpotWeld_Master_000"
    targetHB.AppendHybridShape masterSphere
    masterSphere.Compute

    Dim refMaster As Object: Set refMaster = m_prt.CreateReferenceFromObject(masterSphere)
    Dim k As Long, ptItem As Object, refTargetPt As Object, transWeld As Object
    Dim weldNum As Long: weldNum = 0

    For k = 1 To oPosHB.HybridShapes.count
        Set ptItem = oPosHB.HybridShapes.item(k)
        If ptItem.Name <> "Origin_000" Then
            weldNum = weldNum + 1
            Set refTargetPt = m_prt.CreateReferenceFromObject(ptItem)
            ' 点到点平移 (VectorType = 1)，将 (0,0,0) 母球平移到当前焊点坐标
            Set transWeld = m_HSF.AddNewTranslate(refMaster, 1, refOrigin, refTargetPt)
            transWeld.Name = "SpotWeld_" & Format$(weldNum, "000")
            targetHB.AppendHybridShape transWeld
            transWeld.Compute
        End If
    Next k

    ' 隐藏定位点集与 (0,0,0) 母球
    m_sel.Clear
    m_sel.Add oPosHB
    m_sel.Add masterSphere
    m_sel.VisProperties.SetShow 1
    m_sel.Clear
End Sub

Private Function TryGetPointCoord(ByVal ptObj As Object, ByRef outCoord() As Double) As Boolean
    TryGetPointCoord = False
    On Error Resume Next
    Dim ref As Object: Set ref = m_prt.CreateReferenceFromObject(ptObj)
    Dim meas As Object: Set meas = m_spa.GetMeasurable(ref)
    If Not meas Is Nothing Then
        Dim rawPt(2) As Variant
        meas.GetPoint rawPt
        If Err.Number = 0 Then
            outCoord(0) = CDbl(rawPt(0))
            outCoord(1) = CDbl(rawPt(1))
            outCoord(2) = CDbl(rawPt(2))
            TryGetPointCoord = True
        End If
    End If
    Err.Clear
    On Error GoTo 0
End Function
