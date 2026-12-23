Attribute VB_Name = "MDL_BatchSpotWeld_UDF"
'{GP:4}
'{Ep:BatchCreateSpotWeld_UDF}
'{Caption:批量焊点(UDF实体实例化)}
'{ControlTipText:单选或多选几何图形集，按2层/3层点焊模式分别在同名实体中批量实例化UDF点焊体}
'{BackColor:}
'  %Title 批量生成焊点 (UDF 实体实例化)
' %UI @H  Option   opt_2layer   2层点焊 [True] // 使用两层点焊球模板 (spw2C)
' %UI @H  Option   opt_3layer   3层点焊 [False] // 使用三层点焊二十面体模板 (spw3C)
' %UI @V  Label    lbl_r        焊点球半径(mm): #FFFF00
' %UI @H  TextBox  txt_radius   3.5 // 焊点外接半径 (mm)
' %UI @V  CheckBox chk_splitSub 按pos集生成独立Body [False] // 选中根集时，为每个含pos且不含ref的子集单独建Body
' %UI @V  Button   btn_run      批量实例化焊点 // 支持提前在树上按 Ctrl 多选几何图形集
Option Explicit
Private mWD          As Cls_DynaWD
Private m_Doc        As Document
Private m_workPrtDoc As PartDocument
Private m_prt        As part
Private m_Sel        As Selection
Private m_HSF        As Object
Private m_spa        As Object
Private Const mdlname As String = "MDL_BatchSpotWeld_UDF"
' =========================================================================
' 2层 / 3层 UDF 模板预设配置
' =========================================================================
Private Const UDF_PATH As String = "D:\catia\ENV\CAA\B30\Templates\catas\PWCs.CATPart"
Private Const UDF_2L_NAME As String = "spw2C"
Private Const UDF_3L_NAME As String = "spw3C"
Private WDcolor As Variant
' =========================================================================
' 模板内部定义的输入与发布参数名称
' =========================================================================
Private Const UDF_INPUT_ORI     As String = "ori"
Private Const UDF_PARAM_RADIUS  As String = "weld_r"
' --- 分阶段性能分析器变量 ---
Private m_tCleanOld    As Double
Private m_tLoadFactory As Double
Private m_tExtractPts  As Double
Private m_tSearchVtx   As Double
Private m_tBuildNewPts As Double
Private m_tInstantiate As Double
Private m_tVisProps    As Double
Private m_tUpdateBody  As Double
' --- 入口函数 ---
Public Sub BatchCreateSpotWeld_UDF()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    Set mWD = New Cls_DynaWD
    mWD.ShowToolbar mdlname
End Sub
' --- 按钮回调 1：批量实例化焊点 ---
Public Sub btn_run_click()
    ExecuteBatchCreateUDF
End Sub
' --- 核心主调度 ---
Private Sub ExecuteBatchCreateUDF()
    If mWD Is Nothing Then Exit Sub
    If Not KCL.existWkPrt(m_Doc, m_workPrtDoc, m_prt, m_Sel) Then Exit Sub
    Dim udfName As String, modeName As String
    If GetCtrlBool("opt_2layer") Then
        udfName = UDF_2L_NAME
        modeName = "2层点焊"
        WDcolor = Array(255, 255, 0)
    ElseIf GetCtrlBool("opt_3layer") Then
        udfName = UDF_3L_NAME
        modeName = "3层点焊"
        WDcolor = Array(0, 255, 255)
    Else
        MsgBox "请先选择【2层点焊】或【3层点焊】模式！", vbExclamation, "提示"
        Exit Sub
    End If
    Dim udfpath As String: udfpath = UDF_PATH
    If dir(udfpath) = "" Then
        MsgBox "找不到指定的 UDF 模板文件：" & vbCrLf & udfpath, vbExclamation, "路径错误"
        Exit Sub
    End If
    Dim strR As String: strR = GetCtrlText("txt_radius")
    If Not IsNumeric(strR) Or val(strR) <= 0 Then
        MsgBox "请输入大于 0 的焊点半径！", vbExclamation, "参数错误"
        Exit Sub
    End If
    Dim WDcolor_Radius As Double: WDcolor_Radius = CDbl(strR)
    Dim splitSubSets As Boolean: splitSubSets = GetCtrlBool("chk_splitSub")
    Dim rawSelectedHBs As Object
    Set rawSelectedHBs = GetTargetHybridBodies()
    If rawSelectedHBs.count = 0 Then Exit Sub
    Dim targetHBs As Object
    If splitSubSets Then
        Set targetHBs = ExpandPosSubSets(rawSelectedHBs)
    Else
        Set targetHBs = FilterOutRefHybridBodies(rawSelectedHBs)
    End If
    If targetHBs.count = 0 Then
        MsgBox "所选目标中未找到有效几何图形集(名称含 ""pos"" 的几何集)！", vbInformation, "提示"
        Exit Sub
    End If
    Set m_HSF = m_prt.HybridShapeFactory
    Set m_spa = m_workPrtDoc.GetWorkbench("SPAWorkbench")
    ' 重置各阶段计时器
    m_tCleanOld = 0
    m_tLoadFactory = 0
    m_tExtractPts = 0
    m_tSearchVtx = 0
    m_tBuildNewPts = 0
    m_tInstantiate = 0
    m_tVisProps = 0
    m_tUpdateBody = 0
    Dim t0 As Double, tStep As Double
    KCL.SW_Start
    t0 = KCL.SW_GetTime()
    CatiaFreeze True
    On Error GoTo ErrHandler
    ' [阶段1] 批量清理同名旧 Body
    tStep = KCL.SW_GetTime()
    BatchRemoveOldTargetBodies targetHBs
    m_tCleanOld = KCL.SW_GetTime() - tStep
    ' [阶段2] 加载 UDF 模板工厂
    tStep = KCL.SW_GetTime()
    Dim factory As InstanceFactory
    Set factory = m_prt.GetCustomerFactory("InstanceFactory")
    On Error Resume Next
        factory.EndInstanceFactory
        Err.Clear
    On Error GoTo FactoryLoadErr
        factory.BeginInstanceFactory udfName, udfpath
        factory.InstantiationMode = "Inside"
    On Error GoTo ErrHandler
    m_tLoadFactory = KCL.SW_GetTime() - tStep
    Dim totalWelds As Long: totalWelds = 0
    Dim processedSets As Long: processedSets = 0
    Dim detailMsg As String: detailMsg = ""
    Dim rootHB As HybridBody
    Dim oPosHB As HybridBody
    Dim oTargetBody As body
    Dim createdCount As Long
    Dim createdBodies As Object: Set createdBodies = KCL.Initlst()
    Dim tempPosHBs As Object: Set tempPosHBs = KCL.Initlst()
    For Each rootHB In targetHBs
        ' [阶段3] 提取有效点（内含 Search 与重建 copy_weld_Points 子计时）
        tStep = KCL.SW_GetTime()
        Set oPosHB = ExtractValidPointsFast(rootHB)
        m_tExtractPts = m_tExtractPts + (KCL.SW_GetTime() - tStep)
        If Not oPosHB Is Nothing Then
           ' [阶段4] 循环实例化 UDF 实体
            tStep = KCL.SW_GetTime()
            Set oTargetBody = CreateNewTargetBody(rootHB.Name)
            createdCount = InstantiateSolidWeldUDF(factory, oPosHB, oTargetBody, WDcolor_Radius)
            m_tInstantiate = m_tInstantiate + (KCL.SW_GetTime() - tStep)
            If createdCount > 0 Then
                createdBodies.Add oTargetBody
                tempPosHBs.Add oPosHB
            End If
            totalWelds = totalWelds + createdCount
            processedSets = processedSets + 1
            detailMsg = detailMsg & "  [" & rootHB.Name & "] -> 生成 " & createdCount & " 个" & vbCrLf
        Else
            detailMsg = detailMsg & "  [" & rootHB.Name & "] -> 未提取到有效点 (已跳过)" & vbCrLf
        End If
    Next rootHB
    factory.EndInstanceFactory
    m_prt.UpdateObject oTargetBody
    ' [阶段5] 批量设置显隐与颜色
    tStep = KCL.SW_GetTime()
    m_tVisProps = KCL.SW_GetTime() - tStep
    ' [阶段6] 局部更新目标 Body
    tStep = KCL.SW_GetTime()
    m_tUpdateBody = KCL.SW_GetTime() - tStep
    CatiaFreeze False
    Dim totalElapsed As Double: totalElapsed = KCL.SW_GetTime() - t0
    Dim avgPerWeldMs As Double
    If totalWelds > 0 Then avgPerWeldMs = (totalElapsed * 1000#) / totalWelds
    ' 构建性能分析报告
    Dim perfReport As String
    perfReport = "【分阶段耗时诊断】" & vbCrLf & _
                 "  1. 清理旧Body     : " & FormatTime(m_tCleanOld, totalElapsed) & vbCrLf & _
                 "  2. 加载UDF模板    : " & FormatTime(m_tLoadFactory, totalElapsed) & vbCrLf & _
                 "  3. 提取点集总计   : " & FormatTime(m_tExtractPts, totalElapsed) & vbCrLf & _
                 "     ├─ 拓扑Search  : " & FormatTime(m_tSearchVtx, totalElapsed) & vbCrLf & _
                 "     └─ 建新点集    : " & FormatTime(m_tBuildNewPts, totalElapsed) & vbCrLf & _
                 "  4. UDF实例化循环  : " & FormatTime(m_tInstantiate, totalElapsed) & vbCrLf & _
                 "  5. 批量设色显隐   : " & FormatTime(m_tVisProps, totalElapsed) & vbCrLf & _
                 "  6. Body局部更新   : " & FormatTime(m_tUpdateBody, totalElapsed) & vbCrLf & _
                 "  ----------------------------------------" & vbCrLf & _
                 "  总计耗时：" & Format$(totalElapsed, "0.000") & " 秒 (单点均耗：" & Format$(avgPerWeldMs, "0.0") & " ms)"
    If totalWelds = 0 Then
        MsgBox "所选几何图形集及其有效 ""pos"" 子集中未提取到任何有效点！" & vbCrLf & vbCrLf & perfReport, vbInformation, "提示"
    Else
        MsgBox "UDF 焊点批量实例化完成！" & vbCrLf & _
               "点焊模式：" & modeName & " (" & udfName & ") | 累计生成：" & totalWelds & " 个" & vbCrLf & vbCrLf & _
               perfReport & vbCrLf & vbCrLf & _
               "生成明细：" & vbCrLf & detailMsg, vbInformation, "执行完成 (含性能分析)"
    End If
    Exit Sub
FactoryLoadErr:
    Dim fErrDesc As String: fErrDesc = Err.Description
    On Error Resume Next
    factory.EndInstanceFactory
    CatiaFreeze False
    MsgBox "无法加载 UDF 模板 [" & udfName & "]：" & vbCrLf & fErrDesc, vbCritical, "模板加载错误"
    Exit Sub
ErrHandler:
    Dim errNum As Long: errNum = Err.Number
    Dim errDesc As String: errDesc = Err.Description
    On Error Resume Next
    If Not factory Is Nothing Then factory.EndInstanceFactory
    CatiaFreeze False
    MsgBox "批量实例化 UDF 焊点时发生异常 (" & errNum & ")：" & errDesc, vbCritical, "错误"
End Sub
Private Sub BatchRemoveOldTargetBodies(ByVal targetHBs As Object)
    Dim nameDic As Object: Set nameDic = KCL.InitDic(vbTextCompare)
    Dim hb As HybridBody
    For Each hb In targetHBs
        If Not nameDic.Exists(hb.Name) Then
            nameDic.Add hb.Name, 1
        End If
    Next hb
    If nameDic.count = 0 Then Exit Sub
    m_Sel.Clear
    Dim delCount As Long: delCount = 0
    Dim b As body
    Dim i As Long
    m_prt.InWorkObject = m_prt.MainBody
    For i = m_prt.bodies.count To 1 Step -1
        Set b = m_prt.bodies.item(i)
        If nameDic.Exists(b.Name) Then
            m_Sel.Add b
            delCount = delCount + 1
        End If
    Next i
    If delCount > 0 Then
        m_Sel.Delete
    End If
    m_Sel.Clear
End Sub
Private Function FormatTime(ByVal secVal As Double, ByVal totalVal As Double) As String
    Dim pct As Double
    If totalVal > 0.000001 Then pct = (secVal / totalVal) * 100# Else pct = 0#
    FormatTime = Format$(secVal, "0.000") & " s (" & Format$(pct, "0.0") & "%)"
End Function
' =========================================================================
' Body 批量清理与创建辅助函数
' =========================================================================
Private Function CreateNewTargetBody(ByVal bodyName As String) As body
    Dim b As body
    Set b = m_prt.bodies.Add()
    b.Name = bodyName
    Set CreateNewTargetBody = b
End Function
' =========================================================================
' 极限屏幕与树同步冻结控制
' =========================================================================
Private Sub CatiaFreeze(Optional ByVal ison As Boolean = True)
    On Error Resume Next
    If ison = True Then
        CATIA.DisplayFileAlerts = False
        CATIA.RefreshDisplay = False
        CATIA.HSOSynchronized = False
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
' =========================================================================
' 几何图形集筛选、pos 子集展开与点特征高速提取
' =========================================================================
Private Function GetTargetHybridBodies() As Object
    Dim hbList As Object: Set hbList = KCL.Initlst()
    Dim i As Long
    Dim valObj As Object
    If m_Sel.Count2 > 0 Then
        For i = 1 To m_Sel.Count2
            On Error Resume Next
            Set valObj = m_Sel.Item2(i).Value
            If Err.Number = 0 And Not valObj Is Nothing Then
                If TypeName(valObj) = "HybridBody" Then
                    hbList.Add valObj
                End If
            End If
            Err.Clear
            On Error GoTo 0
        Next i
        m_Sel.Clear
    End If
    If hbList.count > 0 Then
        Set GetTargetHybridBodies = hbList
        Exit Function
    End If
    Dim filter(0) As Variant: filter(0) = "HybridBody"
    Dim picked As Object
    Set picked = KCL.SelectItem("请选择目标几何图形集（支持提前在树上按Ctrl多选）", filter)
    If Not picked Is Nothing Then
        hbList.Add picked
    End If
    Set GetTargetHybridBodies = hbList
End Function
Private Function FilterOutRefHybridBodies(ByVal hbList As Object) As Object
    Dim resList As Object: Set resList = KCL.Initlst()
    Dim hb As HybridBody
    For Each hb In hbList
        If Not IsRefHybridBody(hb.Name) Then
            resList.Add hb
        End If
    Next hb
    Set FilterOutRefHybridBodies = resList
End Function
Private Function ExpandPosSubSets(ByVal rootList As Object) As Object
    Dim expandedList As Object: Set expandedList = KCL.Initlst()
    Dim visited As Object: Set visited = KCL.InitDic(vbTextCompare)
    Dim rootHB As HybridBody
    Dim subList As Object
    Dim subHB As HybridBody
    For Each rootHB In rootList
        If Not IsRefHybridBody(rootHB.Name) Then
            Set subList = KCL.Initlst()
            CollectPosSetsRecursive rootHB, subList
            If subList.count = 0 And InStr(1, rootHB.Name, "pos", vbTextCompare) > 0 Then
                subList.Add rootHB
            End If
            For Each subHB In subList
                If Not visited.Exists(subHB.Name) Then
                    visited.Add subHB.Name, 1
                    expandedList.Add subHB
                End If
            Next subHB
        End If
    Next rootHB
    Set ExpandPosSubSets = expandedList
End Function
Private Function IsRefHybridBody(ByVal hbName As String) As Boolean
    IsRefHybridBody = (InStr(1, hbName, "ref", vbTextCompare) > 0)
End Function
Private Sub CollectPosSetsRecursive(ByVal parentHB As HybridBody, ByRef posSets As Object)
    Dim subHBs As HybridBodies: Set subHBs = parentHB.HybridBodies
    Dim i As Long, childHB As HybridBody
    For i = 1 To subHBs.count
        Set childHB = subHBs.item(i)
        If childHB.Name <> "copy_weld_Points" _
           And Left$(childHB.Name, 4) <> "_tmp" _
           And Not IsRefHybridBody(childHB.Name) Then
            If InStr(1, childHB.Name, "pos", vbTextCompare) > 0 Then
                posSets.Add childHB
            End If
            CollectPosSetsRecursive childHB, posSets
        End If
    Next i
End Sub
' =========================================================================
' 极速版点提取（含内部分段计时）
' =========================================================================
Private Function ExtractValidPointsFast(ByVal rootHB As HybridBody) As HybridBody
    Set ExtractValidPointsFast = Nothing
    If IsRefHybridBody(rootHB.Name) Then Exit Function
    Dim lst_TargetSets As Object, usedCoords As Object, lst_validPts As Object
    Set lst_TargetSets = KCL.Initlst()
    Set lst_validPts = KCL.Initlst()
    Set usedCoords = KCL.InitDic(vbTextCompare)
    lst_TargetSets.Add rootHB
    CollectPosSetsRecursive rootHB, lst_TargetSets
    Dim hb As HybridBody
    Dim oShape As Object, oRef As Object, oMeas As Object, oVertex As Object
    Dim j As Long, k As Long, ptArr(2) As Double, tSub As Double
    Dim rawCoord(2) As Variant, cKey As String
    Dim isDirectPt As Boolean, hasComplexFeat As Boolean
    For Each hb In lst_TargetSets
        If Not IsRefHybridBody(hb.Name) Then
            m_Sel.Clear
            hasComplexFeat = False
            For k = 1 To hb.HybridShapes.count
                Set oShape = hb.HybridShapes.item(k)
                If IsPointOrPointTransform(oShape, isDirectPt) Then
                    If isDirectPt Then
                        On Error Resume Next
                        Set oRef = m_prt.CreateReferenceFromObject(oShape)
                        Set oMeas = m_spa.GetMeasurable(oRef)
                        If Err.Number = 0 And Not oMeas Is Nothing Then
                            oMeas.GetPoint rawCoord
                            If Err.Number = 0 Then
                                cKey = CLng(rawCoord(0) * 100) & "_" & CLng(rawCoord(1) * 100) & "_" & CLng(rawCoord(2) * 100)
                                If Not usedCoords.Exists(cKey) Then
                                    usedCoords.Add cKey, 1
                                    ptArr(0) = CDbl(rawCoord(0))
                                    ptArr(1) = CDbl(rawCoord(1))
                                    ptArr(2) = CDbl(rawCoord(2))
                                    lst_validPts.Add ptArr
                                End If
                            Else
                                Err.Clear
                                hasComplexFeat = True
                                m_Sel.Add oShape
                            End If
                        End If
                        Err.Clear
                        On Error GoTo 0
                    Else
                        hasComplexFeat = True
                        m_Sel.Add oShape
                    End If
                End If
            Next k
            ' 仅针对 Pattern / Symmetry 等复合点集临时开启 HSO 进行拓扑搜索
            If hasComplexFeat Then
                tSub = KCL.SW_GetTime()
                CATIA.HSOSynchronized = True
                m_Sel.Search "Topology.Vertex,sel"
                CATIA.HSOSynchronized = False
                For j = 1 To m_Sel.count
                    On Error Resume Next
                    Set oVertex = m_Sel.item(j).Value
                    If Not oVertex Is Nothing Then
                        Set oMeas = m_spa.GetMeasurable(oVertex)
                        If Err.Number = 0 And Not oMeas Is Nothing Then
                            oMeas.GetPoint rawCoord
                            If Err.Number = 0 Then
                                cKey = CLng(rawCoord(0) * 100) & "_" & CLng(rawCoord(1) * 100) & "_" & CLng(rawCoord(2) * 100)
                                If Not usedCoords.Exists(cKey) Then
                                    usedCoords.Add cKey, 1
                                    ptArr(0) = CDbl(rawCoord(0))
                                    ptArr(1) = CDbl(rawCoord(1))
                                    ptArr(2) = CDbl(rawCoord(2))
                                    lst_validPts.Add ptArr
                                End If
                            End If
                        End If
                    End If
                    Err.Clear
                    On Error GoTo 0
                Next j
                m_tSearchVtx = m_tSearchVtx + (KCL.SW_GetTime() - tSub)
            End If
            m_Sel.Clear
        End If
    Next hb
    If lst_validPts.count = 0 Then Exit Function
    tSub = KCL.SW_GetTime()
    ' 清理旧的 copy_weld_Points
    On Error Resume Next
    Dim oldTmp As HybridBody
    Set oldTmp = rootHB.HybridBodies.item("copy_weld_Points")
    If Not oldTmp Is Nothing Then
        m_Sel.Clear
        m_Sel.Add oldTmp
        m_Sel.Delete
        m_Sel.Clear
    End If
    Err.Clear
    On Error GoTo 0
    ' 重建标准坐标点集 copy_weld_Points
    Dim oResultHB As HybridBody: Set oResultHB = rootHB.HybridBodies.Add()
    oResultHB.Name = "copy_weld_Points"
    Dim idx As Long, vCoord As Variant, oNewPt As Object
    idx = 1
    For Each vCoord In lst_validPts
        Set oNewPt = m_HSF.AddNewPointCoord(vCoord(0), vCoord(1), vCoord(2))
        oNewPt.Name = "pt_" & idx
        oResultHB.AppendHybridShape oNewPt
        idx = idx + 1
    Next vCoord
    m_prt.UpdateObject oResultHB
    m_tBuildNewPts = m_tBuildNewPts + (KCL.SW_GetTime() - tSub)
    Set ExtractValidPointsFast = oResultHB
End Function
' =========================================================================
' 核心模块：纯计算实例化 UDF 实体
' =========================================================================
Private Function InstantiateSolidWeldUDF(ByVal factory As InstanceFactory, _
                                         ByVal oPosHB As HybridBody, _
                                         ByVal oWeldBody As body, _
                                         ByVal radius As Double) As Long
    InstantiateSolidWeldUDF = 0
    m_prt.InWorkObject = oWeldBody
    If oPosHB Is Nothing Then Exit Function
    Dim ptCount, i As Long: ptCount = oPosHB.HybridShapes.count
    If ptCount = 0 Then Exit Function
    Dim needSetRadius As Boolean: needSetRadius = (Abs(radius - 3.5) > 0.0001)
    Dim bodyPrefix As String: bodyPrefix = oWeldBody.Name & "_spotweld_"
    Dim curPt, udfInstance, pRad As Object
    If needSetRadius Then
            For i = 1 To ptCount
                Set curPt = oPosHB.HybridShapes.item(i)
                factory.BeginInstantiate
                    factory.PutInputData UDF_INPUT_ORI, curPt
                    Set udfInstance = factory.Instantiate
                    If Not udfInstance Is Nothing Then
                        udfInstance.Name = bodyPrefix & i
                            On Error Resume Next
                                Set pRad = factory.GetParameter(UDF_PARAM_RADIUS)
                                If Not pRad Is Nothing Then pRad.Value = radius
                                Err.Clear
                            On Error GoTo 0
                        InstantiateSolidWeldUDF = InstantiateSolidWeldUDF + 1
                    End If
                    Call setspwColor(udfInstance)
                    m_prt.UpdateObject udfInstance
                factory.EndInstantiate
            Next i
        Else
              For i = 1 To ptCount
                Set curPt = oPosHB.HybridShapes.item(i)
                factory.BeginInstantiate
                    factory.PutInputData UDF_INPUT_ORI, curPt
                    Set udfInstance = factory.Instantiate
                    If Not udfInstance Is Nothing Then
                        udfInstance.Name = bodyPrefix & i
                        InstantiateSolidWeldUDF = InstantiateSolidWeldUDF + 1
                    End If
                    Call setspwColor(udfInstance)
                    m_prt.UpdateObject udfInstance
                    factory.EndInstantiate
            Next i
     End If
     m_prt.UpdateObject oWeldBody
End Function
Private Function IsPointOrPointTransform(ByVal oShape As Object, ByRef outIsDirectPt As Boolean) As Boolean
    IsPointOrPointTransform = False
    outIsDirectPt = False
    On Error Resume Next
    Dim fType As Long, tName As String
    fType = m_HSF.GetGeometricalFeatureType(oShape)
    tName = TypeName(oShape)
    If fType = 1 And InStr(1, tName, "Pattern", vbTextCompare) = 0 Then
        IsPointOrPointTransform = True
        outIsDirectPt = True
        Exit Function
    End If
    If InStr(1, tName, "Pattern", vbTextCompare) > 0 _
       Or InStr(1, tName, "Symmetry", vbTextCompare) > 0 _
       Or InStr(1, tName, "Translate", vbTextCompare) > 0 _
       Or InStr(1, tName, "Rotate", vbTextCompare) > 0 Then
        IsPointOrPointTransform = True
        outIsDirectPt = False
    End If
    Err.Clear
    On Error GoTo 0
End Function
Private Function GetCtrlText(ByVal ctrlName As String) As String
    GetCtrlText = ""
    Dim ctl As Object: Set ctl = mWD.GetCtrlbyname(ctrlName)
    If Not ctl Is Nothing Then GetCtrlText = Trim$(CStr(ctl.text))
End Function
Private Function GetCtrlBool(ByVal ctrlName As String) As Boolean
    GetCtrlBool = False
    Dim ctl As Object: Set ctl = mWD.GetCtrlbyname(ctrlName)
    If Not ctl Is Nothing Then GetCtrlBool = CBool(ctl.Value)
End Function
Private Sub setspwColor(udfInstance)
    m_Sel.Clear
    m_Sel.Add udfInstance
    m_Sel.VisProperties.SetShow 0
    m_Sel.VisProperties.SetRealColor WDcolor(0), WDcolor(1), WDcolor(2), 1
    m_Sel.Clear
End Sub

