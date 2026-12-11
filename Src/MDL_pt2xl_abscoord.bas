'Attribute VB_Name = "MDL_pt2xl_abscoord"
' 点坐标的导出（支持单点及阵列点，支持绝对/相对坐标）
'{GP:4}
'{EP:Mpt2xl}
'{Caption:批量点坐标}
'{ControlTipText: 提示选择几何图形集后导出下面的点集（含阵列点）}
'{BackColor:}
'----------弹窗信息=----------------------------------
' %UI Label lbL_jpzcs  键盘造车手出品
' %UI Button btnOK  直接导出
' %UI Button btnWcoord 带相对坐标导出
' %UI Button btncancel  取消

Private mdoc As Object, workPrtDoc As Object, oprt As Object
Private HSF As Object, mHBS As Object, msel As Object
Private needtrans As Boolean

Private Const mdlname As String = "MDL_pt2xl_abscoord"

Sub Mpt2xl()
    If Not CanExecute("Productdocument,PartDocument") Then Exit Sub
    
    On Error Resume Next
        Set mdoc = CATIA.ActiveDocument
        Set workPrtDoc = KCL.get_workPartDoc
        Set oprt = Nothing
        Set oprt = workPrtDoc.part
    Err.Clear
    On Error GoTo 0
    If IsNothing(oprt) Then MsgBox "No Activated Part", vbExclamation: Exit Sub
    
    Set HSF = oprt.HybridShapeFactory
    Set mHBS = oprt.HybridBodies
    Set msel = mdoc.Selection
    needtrans = False
    
    Dim oWD As Object
    Set oWD = KCL.new_spWD(mdlname, 1) '1 标识 isvertical=true
    oWD.Show
    
    Select Case oWD.btnClicked
        Case "btnOK"
            Call pt2xl(getHB())
        Case "btnWcoord"
            needtrans = True
            Call pt2xl(getHB())
        Case Else
            Exit Sub
    End Select
End Sub

Function getHB() As Object
    Dim imsg As String: imsg = "请选择点所在的几何图形集"
    Dim filter(0): filter(0) = "HybridBody"
    Dim OHB As Object
    On Error Resume Next
        Set OHB = KCL.SelectItem(imsg, filter)
    On Error GoTo 0
    Set getHB = OHB
End Function

Sub pt2xl(OHB As Object)
    If OHB Is Nothing Then
        MsgBox "操作取消或缺少待操作几何图形集！", vbExclamation
        Exit Sub
    End If
    
    If OHB.HybridShapes.count = 0 Then
        MsgBox "所选图形集为空！", vbExclamation
        Exit Sub
    End If
    
    '======= 若需要相对坐标转换，在循环前统一选择一次参考坐标系
    Dim oAxi As Object
    Set oAxi = Nothing
    If needtrans Then
        Dim axiFilter(0): axiFilter(0) = "AxisSystem"
        On Error Resume Next
            Set oAxi = KCL.SelectItem("请选择参考坐标系 (Axis System)", axiFilter)
        On Error GoTo 0
        If oAxi Is Nothing Then
            MsgBox "未选择坐标系，导出取消！", vbExclamation
            Exit Sub
        End If
    End If
    
    '======= 开启性能优化：关闭屏幕刷新与弹窗警告
    CATIA.RefreshDisplay = False
    CATIA.DisplayFileAlerts = False
    On Error GoTo Cleanup
    
    Dim theSPAWorkbench As Object
    Set theSPAWorkbench = workPrtDoc.GetWorkbench("SPAWorkbench")
    
    ' 预分配动态数组：列 0=序号, 1=名称, 2=X, 3=Y, 4=Z
    Dim capacity As Long: capacity = 256
    Dim arr() As Variant
    ReDim arr(0 To 4, 0 To capacity) ' 先按 (列, 行) 便于 ReDim Preserve 扩容，最后转置
    
    ' 写入表头（第 0 行）
    arr(0, 0) = "序号"
    arr(1, 0) = "名称"
    arr(2, 0) = "X"
    arr(3, 0) = "Y"
    arr(4, 0) = "Z"
    
    Dim validCount As Long: validCount = 0
    Dim k As Long, j As Long
    Dim oShape As Object
    Dim vCount As Long
    Dim oVertex As Object
    Dim oMeasurable As Object
    Dim rawCoord(2) As Variant
    Dim finCoord As Variant
    Dim ptName As String
    
    '======= 逐个特征遍历，兼容单点与阵列点并保留所属特征名称
    For k = 1 To OHB.HybridShapes.count
        Set oShape = OHB.HybridShapes.item(k)
        
        ' 仅筛选 0D 点特征（含单点和点阵列）
        If HSF.GetGeometricalFeatureType(oShape) = 1 Then
            msel.Clear
            msel.Add oShape
            msel.Search "Topology.Vertex,sel"
            
            vCount = msel.count
            For j = 1 To vCount
                On Error Resume Next
                Set oVertex = msel.item(j).Value
                If Not oVertex Is Nothing Then
                    Set oMeasurable = theSPAWorkbench.GetMeasurable(oVertex)
                    If Err.Number = 0 And Not oMeasurable Is Nothing Then
                        oMeasurable.GetPoint rawCoord
                        If Err.Number = 0 Then
                            validCount = validCount + 1
                            
                            ' 动态扩容
                            If validCount > capacity Then
                                capacity = capacity * 2
                                ReDim Preserve arr(0 To 4, 0 To capacity)
                            End If
                            
                            ' 坐标转换判断
                            If needtrans And Not oAxi Is Nothing Then
                                finCoord = TransAxi(rawCoord, oAxi)
                            Else
                                finCoord = rawCoord
                            End If
                            
                            ' 命名规则：单点保留原名，阵列点追加 "_序号"
                            If vCount = 1 Then
                                ptName = oShape.Name
                            Else
                                ptName = oShape.Name & "_" & j
                            End If
                            
                            arr(0, validCount) = validCount
                            arr(1, validCount) = ptName
                            arr(2, validCount) = Round(finCoord(0), 6)
                            arr(3, validCount) = Round(finCoord(1), 6)
                            arr(4, validCount) = Round(finCoord(2), 6)
                        End If
                    End If
                End If
                Err.Clear
                Set oMeasurable = Nothing
                Set oVertex = Nothing
                On Error GoTo Cleanup
                
                If validCount Mod 100 = 0 Then DoEvents
            Next j
        End If
    Next k
    
    msel.Clear
    
    If validCount = 0 Then
        MsgBox "所选图形集中未找到任何有效点或阵列点！", vbExclamation
        GoTo Cleanup
    End If
    
    '======= 转置为标准的 (行, 列) 二维数组以便写入 Excel
    Dim outArr() As Variant
    ReDim outArr(0 To validCount, 0 To 4)
    Dim r As Long, c As Long
    For r = 0 To validCount
        For c = 0 To 4
            outArr(r, c) = arr(c, r)
        Next c
    Next r
    
    ' 恢复屏幕刷新后输出到 Excel
    CATIA.RefreshDisplay = True
    CATIA.DisplayFileAlerts = True
    
    ArrayToxl outArr
    Exit Sub

Cleanup:
    On Error Resume Next
    If Not msel Is Nothing Then msel.Clear
    CATIA.RefreshDisplay = True
    CATIA.DisplayFileAlerts = True
    If Err.Number <> 0 Then
        MsgBox "导出中断 (" & Err.Number & "): " & Err.Description, vbCritical
    End If
End Sub

Sub ArrayToxl(arr2D() As Variant)
    Dim xlApp As Object
    Set xlApp = CreateObject("Excel.Application")
    Dim wbook As Object
    Set wbook = xlApp.Workbooks.Add
    Dim rng As Object
    Set rng = wbook.sheets(1).Range("B2")
    With rng.Resize(UBound(arr2D, 1) + 1, UBound(arr2D, 2) + 1)
        .Value = arr2D
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.ColorIndex = 0
    End With
    xlApp.Visible = True
End Sub

Function TransAxi(acoor As Variant, axi1 As Object) As Variant
    Dim origin(2), xDir(2), yDir(2), zDir(2)
    Dim i As Integer
    axi1.GetOrigin origin
    axi1.GetXAxis xDir
    axi1.GetYAxis yDir
    axi1.GetZAxis zDir
    
    Dim v(2) As Double
    For i = 0 To 2
        v(i) = acoor(i) - origin(i)
    Next i
    
    Dim result(2) As Double
    result(0) = v(0) * xDir(0) + v(1) * xDir(1) + v(2) * xDir(2)
    result(1) = v(0) * yDir(0) + v(1) * yDir(1) + v(2) * yDir(2)
    result(2) = v(0) * zDir(0) + v(1) * zDir(1) + v(2) * zDir(2)
    TransAxi = result
End Function
