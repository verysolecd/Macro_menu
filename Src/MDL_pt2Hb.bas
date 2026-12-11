'{GP:4}
'{EP:Copypointsfromset}
'{Caption:复制点到图形集}
'{ControlTipText: 选择几何图形集后导出其下所有点（含阵列）到新图形集}
'{BackColor:12648447}
Private Const mdlname As String = "MDL_pt2Hb"

Sub Copypointsfromset()
    If Not CanExecute("Productdocument,PartDocument") Then Exit Sub
    
    On Error Resume Next
        Dim oDoc As Object: Set oDoc = CATIA.ActiveDocument
        Dim workPrtDoc As Object: Set workPrtDoc = KCL.get_workPartDoc
        Dim oprt As Object: Set oprt = Nothing: Set oprt = workPrtDoc.part
    Err.Clear
    On Error GoTo 0
    If IsNothing(oprt) Then MsgBox "No activated Part": Exit Sub
    
    Dim HSF As Object
    Set HSF = oprt.HybridShapeFactory
    
    '======= Step 1: 选择源几何图形集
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
    
    '======= 开启性能优化：关闭屏幕刷新与弹窗警告
    CATIA.RefreshDisplay = False
    CATIA.DisplayFileAlerts = False
    On Error GoTo Cleanup
    
    Dim osel As Object
    Set osel = oDoc.Selection
    osel.Clear
    
    '======= Step 2: 仅筛选 0D 点特征（含单点和点阵列）
    Dim k As Long
    Dim oShape As Object
    Dim ptFeatCount As Long: ptFeatCount = 0
    
    For k = 1 To isel.HybridShapes.count
        Set oShape = isel.HybridShapes.item(k)
        If HSF.GetGeometricalFeatureType(oShape) = 1 Then
            osel.Add oShape
            ptFeatCount = ptFeatCount + 1
        End If
    Next k
    
    If ptFeatCount = 0 Then
        MsgBox "所选图形集中未找到任何点或点阵列！", vbExclamation
        GoTo Cleanup
    End If
    
    '======= Step 3: 提取拓扑顶点（仅在选中的点特征内搜索）
    osel.Search "Topology.Vertex,sel"
    
    Dim vCount As Long
    vCount = osel.count
    If vCount = 0 Then
        MsgBox "未提取到任何有效点顶点！", vbExclamation
        GoTo Cleanup
    End If
    
    ' 安全阈值保护：防止误选超大曲面导致上万个顶点卡死
    If vCount > 5000 Then
        CATIA.RefreshDisplay = True
        If MsgBox("检测到 " & vCount & " 个点，数量较多可能耗时，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            GoTo Cleanup
        End If
        CATIA.RefreshDisplay = False
    End If
    
    '======= Step 4: 批量读取 XYZ 坐标
    Dim theSPAWorkbench As Object
    Set theSPAWorkbench = workPrtDoc.GetWorkbench("SPAWorkbench")
    
    Dim ptCoords() As Double
    ReDim ptCoords(1 To vCount, 1 To 3)
    
    Dim validCount As Long: validCount = 0
    Dim j As Long
    Dim oVertex As Object
    Dim oMeasurable As Object
    Dim tmpCoord(2) As Variant
    
    For j = 1 To vCount
        On Error Resume Next
        Set oVertex = osel.item(j).Value
        If Not oVertex Is Nothing Then
            Set oMeasurable = theSPAWorkbench.GetMeasurable(oVertex)
            If Err.Number = 0 And Not oMeasurable Is Nothing Then
                oMeasurable.GetPoint tmpCoord
                If Err.Number = 0 Then
                    validCount = validCount + 1
                    ptCoords(validCount, 1) = tmpCoord(0)
                    ptCoords(validCount, 2) = tmpCoord(1)
                    ptCoords(validCount, 3) = tmpCoord(2)
                End If
            End If
        End If
        Err.Clear
        Set oMeasurable = Nothing
        Set oVertex = Nothing
        On Error GoTo Cleanup
        
        ' 每处理 100 个点释放一次系统消息队列，防止 Windows 判定 CATIA 未响应白屏
        If j Mod 100 = 0 Then DoEvents
    Next j
    
    osel.Clear
    
    If validCount = 0 Then
        MsgBox "未能读取到有效点坐标！", vbExclamation
        GoTo Cleanup
    End If
    
    
    
     '======= Step 5: 生成独立坐标点到新图形集，并直接加入选择集
    Dim oTargetHb As Object
    Set oTargetHb = oprt.HybridBodies.Add()
    oTargetHb.Name = "extracted points"
    
    osel.Clear
    Dim i As Long
    Dim oPt As Object
    For i = 1 To validCount
        Set oPt = HSF.AddNewPointCoord(ptCoords(i, 1), ptCoords(i, 2), ptCoords(i, 3))
        oPt.Name = "pt_" & i
        oTargetHb.AppendHybridShape oPt
        osel.Add oPt    ' 直接选中刚创建的点，无需后续再 Search
        If i Mod 100 = 0 Then DoEvents
    Next i
    
    oprt.Update
    
    '======= Step 6: 批量设置点符号为圆圈 (3 = 空心圆, 5 = 实心圆, 6 方块)
    If osel.count > 0 Then
        osel.VisProperties.SetSymbolType 3
    End If
    osel.Clear
    
    ' 恢复屏幕刷新后再弹窗
    CATIA.RefreshDisplay = True
    CATIA.DisplayFileAlerts = True
    MsgBox "完成！共提取并打散 " & validCount & " 个独立点到 'extracted points' 图形集。"
    Exit Sub

Cleanup:
    ' 异常退出保护：确保无论发生什么错误，屏幕刷新都能恢复正常
    On Error Resume Next
    If Not osel Is Nothing Then osel.Clear
    CATIA.RefreshDisplay = True
    CATIA.DisplayFileAlerts = True
    If Err.Number <> 0 Then
        MsgBox "运行中断 (" & Err.Number & "): " & Err.Description, vbCritical
    End If
End Sub
