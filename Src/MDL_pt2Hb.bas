Attribute VB_Name = "MDL_pt2Hb"

'{GP:4}
'{EP:Copypointsfromset}
'{Caption:复制点到图形集}
'{ControlTipText: 选择几何图形集后导出其下所有点（含阵列与变换点）到新图形集}
'{BackColor:12648447}
Option Explicit

Private Const mdlname As String = "MDL_pt2Hb"

Public Sub Copypointsfromset()
    If Not CanExecute("Productdocument,PartDocument") Then Exit Sub
    
    On Error Resume Next
        Dim oDoc As Object: Set oDoc = CATIA.ActiveDocument
        Dim workPrtDoc As Object: Set workPrtDoc = KCL.get_workPartDoc
        Dim oprt As Object: Set oprt = Nothing: Set oprt = workPrtDoc.part
    Err.Clear
    On Error GoTo 0
    If IsNothing(oprt) Then MsgBox "No activated Part": Exit Sub
    
    Dim hsf As Object
    Set hsf = oprt.HybridShapeFactory
    
    '======= Step 1: 选择源几何图形集（交互必须在冻结前）
    Dim isel As Object
    Set isel = Nothing
    Dim imsg As String: imsg = "请选择一个几何图形集"
    Dim filter(0): filter(0) = "HybridBody"
    On Error Resume Next
        Set isel = KCL.SelectItem(imsg, filter)
    On Error GoTo 0
    If isel Is Nothing Then MsgBox "操作取消": Exit Sub
    
    If isel.HybridShapes.count = 0 Then
        MsgBox "所选图形集为空！", vbExclamation
        Exit Sub
    End If
    
    '======= 开启性能优化冻结
    KCL.CatiaFreeze True
    On Error GoTo Cleanup
    
    Dim osel As Object
    Set osel = oDoc.Selection
    osel.Clear
    
    Dim theSPAWorkbench As Object
    Set theSPAWorkbench = workPrtDoc.GetWorkbench("SPAWorkbench")
    
    Dim ptList As Object: Set ptList = KCL.Initlst()
    Dim ptArr(2) As Double
    Dim tmpCoord(2) As Variant
    Dim oShape As Object, oRef As Object, oMeasurable As Object, oVertex As Object
    Dim k As Long, j As Long
    Dim hasComplexFeat As Boolean: hasComplexFeat = False
    Dim fType As Long, tName As String
    
    '======= Step 2: 双通道筛选 — 单点直接读取坐标，阵列/变换特征入池等待批量 Search
    For k = 1 To isel.HybridShapes.count
        Set oShape = isel.HybridShapes.item(k)
        fType = 0
        On Error Resume Next
        fType = hsf.GetGeometricalFeatureType(oShape)
        tName = TypeName(oShape)
        Err.Clear
        On Error GoTo Cleanup
        
        If fType = 1 And InStr(1, tName, "Pattern", vbTextCompare) = 0 Then
            ' 通道A：普通单点 -> 免 Search 直接测量
            On Error Resume Next
            Set oRef = oprt.CreateReferenceFromObject(oShape)
            Set oMeasurable = theSPAWorkbench.GetMeasurable(oRef)
            If Err.Number = 0 And Not oMeasurable Is Nothing Then
                oMeasurable.GetPoint tmpCoord
                If Err.Number = 0 Then
                    ptArr(0) = CDbl(tmpCoord(0))
                    ptArr(1) = CDbl(tmpCoord(1))
                    ptArr(2) = CDbl(tmpCoord(2))
                    ptList.Add ptArr
                Else
                    Err.Clear
                    osel.Add oShape
                    hasComplexFeat = True
                End If
            End If
            Err.Clear
            Set oMeasurable = Nothing
            Set oRef = Nothing
            On Error GoTo Cleanup
        ElseIf InStr(1, tName, "Pattern", vbTextCompare) > 0 _
            Or InStr(1, tName, "Symmetry", vbTextCompare) > 0 _
            Or InStr(1, tName, "Translate", vbTextCompare) > 0 _
            Or InStr(1, tName, "Rotate", vbTextCompare) > 0 Then
            ' 通道B：点阵列及平移/旋转/对称点变换 -> 统一入池批量搜索
            osel.Add oShape
            hasComplexFeat = True
        End If
    Next k
    
    '======= Step 3: 仅针对复合点特征执行一次拓扑顶点 Search
    If hasComplexFeat Then
        CATIA.HSOSynchronized = True
        osel.Search "Topology.Vertex,sel"
        CATIA.HSOSynchronized = False
        
        Dim vCount As Long: vCount = osel.count
        If vCount > 5000 Then
            KCL.CatiaFreeze False
            If MsgBox("复合特征检测到 " & vCount & " 个顶点，数量较多可能耗时，是否继续？", vbYesNo + vbQuestion) = vbNo Then
                osel.Clear
                Exit Sub
            End If
            KCL.CatiaFreeze True
        End If
        
        For j = 1 To vCount
            On Error Resume Next
            Set oVertex = osel.item(j).Value
            If Not oVertex Is Nothing Then
                Set oMeasurable = theSPAWorkbench.GetMeasurable(oVertex)
                If Err.Number = 0 And Not oMeasurable Is Nothing Then
                    oMeasurable.GetPoint tmpCoord
                    If Err.Number = 0 Then
                        ptArr(0) = CDbl(tmpCoord(0))
                        ptArr(1) = CDbl(tmpCoord(1))
                        ptArr(2) = CDbl(tmpCoord(2))
                        ptList.Add ptArr
                    End If
                End If
            End If
            Err.Clear
            Set oMeasurable = Nothing
            Set oVertex = Nothing
            On Error GoTo Cleanup
            
            If j Mod 100 = 0 Then DoEvents
        Next j
    End If
    osel.Clear
    
    Dim validCount As Long: validCount = ptList.count
    If validCount = 0 Then
        KCL.CatiaFreeze False
        MsgBox "所选图形集中未找到任何有效点或点阵列！", vbExclamation
        Exit Sub
    End If
    
    '======= Step 4: 生成独立坐标点到新图形集，并直接加入选择集
    Dim oTargetHb As Object
    Set oTargetHb = oprt.HybridBodies.Add()
    oTargetHb.Name = "extracted points"
    
    Dim i As Long
    Dim oPt As Object
    Dim vCoord As Variant
    i = 1
    For Each vCoord In ptList
        Set oPt = hsf.AddNewPointCoord(vCoord(0), vCoord(1), vCoord(2))
        oPt.Name = "pt_" & i
        oTargetHb.AppendHybridShape oPt
        osel.Add oPt
        If i Mod 100 = 0 Then DoEvents
        i = i + 1
    Next vCoord
    
    oprt.UpdateObject oTargetHb
    
    '======= Step 5: 批量设置点符号为圆圈 (3 = 空心圆, 5 = 实心圆, 6 = 方块)
    If osel.count > 0 Then
        osel.VisProperties.SetSymbolType 3
    End If
    osel.Clear
    
    ' 解冻刷新后再弹窗
    KCL.CatiaFreeze False
    MsgBox "完成！共提取并打散 " & validCount & " 个独立点到 'extracted points' 图形集。"
    Exit Sub

Cleanup:
    Dim errNum As Long: errNum = Err.Number
    Dim errDesc As String: errDesc = Err.Description
    On Error Resume Next
    If Not osel Is Nothing Then osel.Clear
    KCL.CatiaFreeze False
    If errNum <> 0 Then
        MsgBox "运行中断 (" & errNum & "): " & errDesc, vbCritical
    End If
End Sub


