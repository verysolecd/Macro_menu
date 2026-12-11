'{GP:4}
'{Ep:BatchCreateSpotWeld_UDF}
'{Caption:批量焊点(UDF实体实例化)}
'{ControlTipText:提取选中集直属点及含pos子集点，在独立实体中批量实例化spw2c实体球}
'{BackColor:}

'%Title 批量生成焊点 (spw2c 实体球实例化)
' %UI Label    lbl_udf     UDF模板名称:
' %UI TextBox  txt_udfName spw2c
' %UI Label    lbl_path    UDF模板路径:
' %UI TextBox  txt_udfPath D:\catia\ENV\CAA\B30\Templates\catas\PWCs.CATPart
' %UI Label    lbl_r       焊点球半径 weld_r4 (mm):
' %UI TextBox  txt_radius  3.5
' %UI CheckBox chk_hidePt  生成后自动隐藏原始点 [False]
' %UI Button   btnOK       批量实例化焊点
' %UI Button   btncancel   取消

Option Explicit

Private m_Doc        As Document
Private m_workPrtDoc As PartDocument
Private m_prt        As part
Private m_sel        As Selection
Private m_HSF        As Object
Private m_spa        As Object

Private Const mdlname As String = "MDL_BatchSpotWeld_UDF"

' =========================================================================
' 模板内部定义的输入与发布参数名称
' =========================================================================
Private Const DEFAULT_UDF_NAME  As String = "spw2c"
Private Const DEFAULT_UDF_PATH  As String = "D:\catia\ENV\CAA\B30\Templates\catas\PWCs.CATPart"
Private Const UDF_INPUT_ORI     As String = "ori"
Private Const UDF_PARAM_X       As String = "X"
Private Const UDF_PARAM_Y       As String = "Y"
Private Const UDF_PARAM_Z       As String = "Z"
Private Const UDF_PARAM_RADIUS  As String = "weld_r4"

Public Sub BatchCreateSpotWeld_UDF()
    If Not KCL.existWkPrt(m_Doc, m_workPrtDoc, m_prt, m_sel) Then Exit Sub
    
    Dim res As Object: Set res = KCL.new_spWD(mdlname).Results
    If res("btn_clicked") <> "btnOK" Then Exit Sub
    
    ' 1. 参数与路径读取（若UI为空则自动回退到预设常量）
    Dim udfName As String: udfName = Trim$(CStr(res("txt_udfName")))
    If udfName = "" Then udfName = DEFAULT_UDF_NAME
    
    Dim udfPath As String: udfPath = Trim$(CStr(res("txt_udfPath")))
    If udfPath = "" Then udfPath = DEFAULT_UDF_PATH
    
    If dir(udfPath) = "" Then
        MsgBox "找不到指定的 UDF 模板文件：" & vbCrLf & udfPath, vbExclamation, "路径错误"
        Exit Sub
    End If
    
    Dim weldRadius As Double
    If Not IsNumeric(res("txt_radius")) Or val(res("txt_radius")) <= 0 Then
        MsgBox "请输入大于 0 的有效焊点球半径！", vbExclamation, "参数错误"
        Exit Sub
    End If
    weldRadius = CDbl(res("txt_radius"))
    Dim hideOrigPt As Boolean: hideOrigPt = CBool(res("chk_hidePt"))

    ' 2. 获取目标几何图形集
    Dim rootHB As HybridBody: Set rootHB = GetTargetHybridBody()
    If rootHB Is Nothing Then Exit Sub

    Set m_HSF = m_prt.HybridShapeFactory
    Set m_spa = m_workPrtDoc.GetWorkbench("SPAWorkbench")

    CATIA.RefreshDisplay = False
    CATIA.DisplayFileAlerts = False
    On Error GoTo ErrHandler

    ' 3. 提取直属点与含 "pos" 子集中的所有点（含阵列打散与坐标去重）
    Dim oPosHB As HybridBody
    Set oPosHB = ExtractValidPointsFast(rootHB, hideOrigPt)

    If oPosHB Is Nothing Then
        CATIA.RefreshDisplay = True
        CATIA.DisplayFileAlerts = True
        MsgBox "在【" & rootHB.Name & "】及其包含 ""pos"" 的子几何集中未提取到任何有效点！", vbInformation, "提示"
        Exit Sub
    End If

    ' 4. 在独立实体 Body 中批量实例化 UserFeature 实体球
    Dim createdCount As Long
    createdCount = InstantiateSolidWeldUDF(oPosHB, udfName, udfPath, weldRadius)

    ' 5. 隐藏临时提取的定位点集
    m_sel.Clear
    m_sel.Add oPosHB
    m_sel.VisProperties.SetShow 1
    m_sel.Clear

    m_prt.Update
    CATIA.RefreshDisplay = True
    CATIA.DisplayFileAlerts = True

    MsgBox "UDF 实体焊点球批量实例化完成！" & vbCrLf & _
           "模板名称：" & udfName & vbCrLf & _
           "成功生成实体焊点：" & createdCount & " 个" & vbCrLf & _
           "存放实体几何体：SpotWeld_UDF_Body" & vbCrLf & _
           "定位点几何集：" & oPosHB.Name, vbInformation, "执行完成"
    Exit Sub

ErrHandler:
    CATIA.RefreshDisplay = True
    CATIA.DisplayFileAlerts = True
    MsgBox "批量实例化 UDF 焊点时发生异常 (" & Err.Number & ")：" & Err.Description, vbCritical, "错误"
End Sub

' =========================================================================
' =========================================================================
' 核心模块：创建独立实体 Body 并批量实例化 UDF 实体球（已修复 PutInputData）
' =========================================================================
Private Function InstantiateSolidWeldUDF(ByVal oPosHB As HybridBody, _
                                         ByVal udfName As String, _
                                         ByVal udfPath As String, _
                                         ByVal radius As Double) As Long
    InstantiateSolidWeldUDF = 0
    Dim ptCount As Long: ptCount = oPosHB.HybridShapes.count
    If ptCount = 0 Then Exit Function

    ' 1. 创建专属实体 Body 存放所有生成的实体球，并设为当前工作对象
    Dim oWeldBody As body
    Set oWeldBody = m_prt.bodies.Add()
    oWeldBody.Name = "SpotWeld_UDF_Body"
    m_prt.InWorkObject = oWeldBody

    ' 2. 获取并初始化 InstanceFactory（使用强类型接口）
    Dim factory As InstanceFactory
    Set factory = m_prt.GetCustomerFactory("InstanceFactory")

    ' 防御性清理：防止上次宏中断导致工厂会话未关闭
    On Error Resume Next
    factory.EndInstanceFactory
    Err.Clear
    On Error GoTo 0

    factory.BeginInstanceFactory udfName, udfPath
    factory.InstantiationMode = "Inside"

    Dim i As Long
    Dim curPt As Object
    Dim coord(2) As Double
    Dim udfInstance As Object

    For i = 1 To ptCount
        Set curPt = oPosHB.HybridShapes.item(i)

        If TryGetPointCoord(curPt, coord) Then
            ' 启动单次实例化
            factory.BeginInstantiate

            ' 关键修复：直接传入点特征对象 curPt，而不是 Reference
            factory.PutInputData UDF_INPUT_ORI, curPt

'            ' 赋值发布的 4 个参数: X, Y, Z, weld_r4
'            SetUdfLengthParam factory, UDF_PARAM_X, coord(0)
'            SetUdfLengthParam factory, UDF_PARAM_Y, coord(1)
'            SetUdfLengthParam factory, UDF_PARAM_Z, coord(2)
'            SetUdfLengthParam factory, UDF_PARAM_RADIUS, radius

            ' 执行实例化并命名
            Set udfInstance = factory.Instantiate
            If Not udfInstance Is Nothing Then
                udfInstance.Name = "SpotWeld_" & i
                InstantiateSolidWeldUDF = InstantiateSolidWeldUDF + 1
            End If

            ' 结束单次实例化
            factory.EndInstantiate
        End If

        If i Mod 50 = 0 Then DoEvents
    Next i

    ' 3. 结束工厂会话并释放模板文件占用
    factory.EndInstanceFactory
End Function

' =========================================================================
' 辅助函数：安全赋值 UDF 长度参数（mm）
' =========================================================================
Private Sub SetUdfLengthParam(ByVal factory As Object, ByVal paramName As String, ByVal valMm As Double)
    On Error Resume Next
    Dim p As Object
    Set p = factory.GetParameter(paramName)
    If Not p Is Nothing Then
        p.ValuateFromString Replace(CStr(valMm), ",", ".") & "mm"
    End If
    Err.Clear
    On Error GoTo 0
End Sub

' =========================================================================
' 高效点提取模块：结合拓扑顶点打散（支持点阵列）与坐标去重
' =========================================================================
Private Function ExtractValidPointsFast(ByVal rootHB As HybridBody, ByVal hideOrigPt As Boolean) As HybridBody
    Set ExtractValidPointsFast = Nothing

    Dim targetSets As Object: Set targetSets = KCL.Initlst()
    targetSets.Add rootHB
    CollectPosSetsRecursive rootHB, targetSets

    Dim usedCoords As Object: Set usedCoords = KCL.InitDic(vbTextCompare)
    Dim validPts As Object: Set validPts = KCL.Initlst()

    Dim hb As HybridBody
    Dim k As Long, oShape As Object
    Dim j As Long, oVertex As Object, oMeas As Object
    Dim rawCoord(2) As Variant, cKey As String
    Dim ptArr(2) As Double

    For Each hb In targetSets
        m_sel.Clear
        Dim hasPtFeat As Boolean: hasPtFeat = False

        For k = 1 To hb.HybridShapes.count
            Set oShape = hb.HybridShapes.item(k)
            If m_HSF.GetGeometricalFeatureType(oShape) = 1 Then
                m_sel.Add oShape
                hasPtFeat = True
            End If
        Next k

        If hasPtFeat Then
            If hideOrigPt Then m_sel.VisProperties.SetShow 1
            
            m_sel.Search "Topology.Vertex,sel"
            For j = 1 To m_sel.count
                On Error Resume Next
                Set oVertex = m_sel.item(j).Value
                If Not oVertex Is Nothing Then
                    Set oMeas = m_spa.GetMeasurable(oVertex)
                    If Err.Number = 0 And Not oMeas Is Nothing Then
                        oMeas.GetPoint rawCoord
                        If Err.Number = 0 Then
                            cKey = Format$(rawCoord(0), "0.00") & "_" & Format$(rawCoord(1), "0.00") & "_" & Format$(rawCoord(2), "0.00")
                            If Not usedCoords.Exists(cKey) Then
                                usedCoords.Add cKey, 1
                                ptArr(0) = CDbl(rawCoord(0))
                                ptArr(1) = CDbl(rawCoord(1))
                                ptArr(2) = CDbl(rawCoord(2))
                                validPts.Add ptArr
                            End If
                        End If
                    End If
                End If
                Err.Clear
                On Error GoTo 0
            Next j
        End If
        m_sel.Clear
    Next hb

    If validPts.count = 0 Then Exit Function

    Dim oResultHB As HybridBody: Set oResultHB = rootHB.HybridBodies.Add()
    oResultHB.Name = "copy_weld_Points"

    Dim idx As Long, vCoord As Variant, oNewPt As Object
    idx = 1
    For Each vCoord In validPts
        Set oNewPt = m_HSF.AddNewPointCoord(vCoord(0), vCoord(1), vCoord(2))
        oNewPt.Name = "pt_" & idx
        oResultHB.AppendHybridShape oNewPt
        idx = idx + 1
        If idx Mod 100 = 0 Then DoEvents
    Next vCoord

    m_prt.Update
    Set ExtractValidPointsFast = oResultHB
End Function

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
Private Sub CollectPosSetsRecursive(ByVal parentHB As HybridBody, ByRef posSets As Object)
Dim subHBs As HybridBodies: Set subHBs = parentHB.HybridBodies
Dim i As Long, childHB As HybridBody
For i = 1 To subHBs.count
Set childHB = subHBs.item(i)
If childHB.Name <> "copy_weld_Points" And Left$(childHB.Name, 4) <> "_tmp" Then
If InStr(1, childHB.Name, "pos", vbTextCompare) > 0 Then
posSets.Add childHB
End If
CollectPosSetsRecursive childHB, posSets
End If
Next i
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
