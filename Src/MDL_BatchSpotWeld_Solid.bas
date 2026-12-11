'{GP:4}
'{Ep:BatchCreateSpotWeld_Solid}
'{Caption:批量焊点(实体阵列)}
'{ControlTipText:提取选中集直属点及含pos子集点，在专属实体中生成(0,0,0)实体球及UserPattern用户阵列}
'{BackColor:}

'%Title 批量生成焊点 (实体 UserPattern 版)
' %UI Label    lbl_r       焊点球半径 (mm):
' %UI TextBox  txt_radius  3.5
' %UI CheckBox chk_hidePt  生成后自动隐藏原始点 [False]
' %UI Button   btnOK       生成实体阵列焊点
' %UI Button   btncancel   取消

Option Explicit

Private m_Doc        As Document
Private m_workPrtDoc As PartDocument
Private m_prt
Private m_sel        As Selection
Private m_HSF        As Object
Private m_SF         As Object
Private m_spa        As Object

Private Const mdlname As String = "MDL_BatchSpotWeld_Solid"

Public Sub BatchCreateSpotWeld_Solid()
    If Not KCL.existWkPrt(m_Doc, m_workPrtDoc, m_prt, m_sel) Then Exit Sub
    Dim res As Object: Set res = KCL.new_spWD(mdlname).Results
    If res("btn_clicked") <> "btnOK" Then Exit Sub
    On Error GoTo ErrHandler
    Dim weldRadius As Double
    If Not IsNumeric(res("txt_radius")) Or val(res("txt_radius")) <= 0 Then
        MsgBox "请输入大于 0 的有效焊点球半径！", vbExclamation, "参数错误"
        Exit Sub
    End If
    weldRadius = CDbl(res("txt_radius"))
    Dim hideOrigPt As Boolean: hideOrigPt = CBool(res("chk_hidePt"))

    Dim rootHB As HybridBody: Set rootHB = GetTargetHybridBody()
    If rootHB Is Nothing Then Exit Sub

    Set m_HSF = m_prt.HybridShapeFactory
    Set m_SF = m_prt.ShapeFactory
    Set m_spa = m_workPrtDoc.GetWorkbench("SPAWorkbench")

    Dim oPosHB As HybridBody
    Set oPosHB = ExtractValidPointsByPt2Hb(rootHB, hideOrigPt)

    If oPosHB Is Nothing Then
        MsgBox "在【" & rootHB.Name & "】及其包含 ""pos"" 的子几何集中未提取到任何点！", vbInformation, "提示"
        Exit Sub
    End If
    BuildSolidUserPatternWelds rootHB, oPosHB, weldRadius
    m_prt.Update
    MsgBox "实体用户阵列焊点生成完成！" & vbCrLf & _
           "定位点几何集：" & oPosHB.Name & vbCrLf & _
           "已生成独立焊点实体及 UserPattern 用户阵列特征。", vbInformation, "执行完成"
    Exit Sub

ErrHandler:
    MsgBox "批量生成实体焊点时发生异常：" & Err.Description, vbCritical, "错误"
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

Private Function ExtractValidPointsByPt2Hb(ByVal rootHB As HybridBody, ByVal hideOrigPt As Boolean) As HybridBody
    Set ExtractValidPointsByPt2Hb = Nothing

    Dim posSets As Object: Set posSets = KCL.Initlst()
    CollectPosSetsRecursive rootHB, posSets

    Dim oResultHB As HybridBody: Set oResultHB = rootHB.HybridBodies.Add()
    oResultHB.Name = "copy_weld_Points"

    Dim usedCoords As Object: Set usedCoords = KCL.InitDic(vbTextCompare)
    Dim ptIdx As Long: ptIdx = 1

    ' 1. 提取 rootHB 直属特征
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

    ' 2. 提取名称包含 "pos" 的子集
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
        If childHB.Name <> "Weld_Pos_Points" And childHB.Name <> "Origin_Ref" And Left$(childHB.Name, 4) <> "_tmp" Then
            If InStr(1, childHB.Name, "pos", vbTextCompare) > 0 Then
                posSets.Add childHB
            End If
            CollectPosSetsRecursive childHB, posSets
        End If
    Next i
End Sub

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
    osel.Copy

    osel.Clear
    osel.Add oTempHb
    osel.PasteSpecial "CATPrtResultWithOutLink"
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

Private Sub BuildSolidUserPatternWelds(ByVal rootHB As HybridBody, _
                                       ByVal oPosHB As HybridBody, _
                                       ByVal radius As Double)
    ' 1. 在 rootHB 下独立创建 Origin_Ref
    Dim auxHB As HybridBody: Set auxHB = rootHB.HybridBodies.Add()
    auxHB.Name = "Origin_Ref"

    Dim ptOrigin As Object: Set ptOrigin = m_HSF.AddNewPointCoord(0#, 0#, 0#)
    ptOrigin.Name = "Origin_000"
    auxHB.AppendHybridShape ptOrigin
    ForceCatiaSync ptOrigin

    Dim refOrigin As Object: Set refOrigin = m_prt.CreateReferenceFromObject(ptOrigin)
    Dim surfSphere As Object
    Set surfSphere = m_HSF.AddNewSphere(refOrigin, Nothing, radius, -90#, 90#, 0#, 360#)
    surfSphere.Limitation = 1
    surfSphere.Name = "SurfSphere_000"
    auxHB.AppendHybridShape surfSphere
    m_prt.UpdateObject surfSphere

   ' 2. 创建临时聚合实体 Body，生成 (0,0,0) 母球并立即更新特征与所属 Body
    Dim tempBody As body: Set tempBody = m_prt.bodies.Add()
    tempBody.Name = "_Temp_SpotWeld_Array"
    m_prt.InWorkObject = tempBody

    Dim refSurfSphere As Object: Set refSurfSphere = m_prt.CreateReferenceFromObject(surfSphere)
    Dim masterSolidSphere As Object
    Set masterSolidSphere = m_SF.AddNewCloseSurface(refSurfSphere)
    masterSolidSphere.Name = "SpotWeld_Master_000"
    m_prt.Update
     ForceCatiaSync masterSolidSphere
     ForceCatiaSync tempBody

    ' 3. 创建 UserPattern 关联定位集与原点，并立即更新 UserPattern 与所属 Body
    Dim userPat As Object
    Set userPat = m_SF.AddNewUserPattern(masterSolidSphere, oPosHB.HybridShapes.count)
 
     ForceCatiaSync
    userPat.AddFeatureToLocatePositions oPosHB
   ForceCatiaSync
    userPat.Name = "SpotWeld_UserPattern"
   ForceCatiaSync
     ForceCatiaSync userPat
     ForceCatiaSync tempBody
     ForceCatiaSync

    ' 4. 隐藏定位点集与辅助参考集
    m_sel.Clear
    m_sel.Add oPosHB
    m_sel.Add auxHB
    m_sel.VisProperties.SetShow 1
    m_sel.Clear
    
    m_prt.Update
    m_prt.Update
    
    
    m_prt.Update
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


' --- 强制同步 CATIA 几何计算与主线程消息队列，防止异步抢跑报错 ---
Private Sub ForceCatiaSync(Optional ByVal targetObj As Object = Nothing)
    On Error Resume Next
    If Not targetObj Is Nothing Then
        m_prt.UpdateObject targetObj
    End If
    m_prt.Update
    CATIA.RefreshDisplay = True
    If CATIA.Windows.count > 0 Then
        CATIA.ActiveWindow.ActiveViewer.Update
    End If
    Err.Clear
    On Error GoTo 0

    ' 连续释放两次消息泵，确保 CATIA 内部事件与剪贴板状态完全落盘
    DoEvents
    DoEvents
End Sub
