Attribute VB_Name = "RW_Cbom"
'------宏信息-----------------------------------------------------
'{GP:1}
'{Ep:cBom}
'{Caption:BOM管理}
'{ControlTipText:一键生成BOM(标准/GX格式)及Excel修改双向同步回CATIA}
'{BackColor:16744703}
'------弹窗控件----------------------------------------------------
' %UI Label lbL_jpzcs  键盘造车手出品 #FFFF00
' %UI CheckBox chk_capture   是否同时截图到catia
' %UI CheckBox chk_GXfmt   是否GX格式
' %UI CheckBox chk_syncInst   回写时排序实例名
' %UI Button btn_GenBOM  生成BOM到Excel
' %UI Button btn_SyncBOM  回写修改到CATIA
Option Explicit
Private mWD As Cls_DynaWD
Private Const mdlname As String = "RW_Cbom"
' 主入口：启动非模态悬浮工具栏
Sub cBom()
    If Not KCL.CanExecute("ProductDocument,partdocument") Then Exit Sub
    If Pdm Is Nothing Then Set Pdm = New Cls_PDM
    Set mWD = New Cls_DynaWD
    mWD.ShowToolbar mdlname
End Sub
' 实时读取复选框状态（非模态工具栏直接读控件 Value）
Private Function GetChkState(ByVal ctrlName As String, Optional ByVal defVal As Boolean = False) As Boolean
    GetChkState = defVal
    If mWD Is Nothing Then Exit Function
    Dim chk As Object
    On Error Resume Next
    Set chk = mWD.GetCtrlbyname(ctrlName)
    If Not chk Is Nothing Then
        GetChkState = CBool(chk.Value)
    End If
    On Error GoTo 0
End Function
' 静默获取当前激活文档的顶层根产品（跳过交互选择弹窗）
Private Function GetActiveRootProduct() As Object
    Set GetActiveRootProduct = Nothing
    On Error Resume Next
    If CATIA.Documents.count > 0 Then
        Set GetActiveRootProduct = CATIA.ActiveDocument.Product
    End If
    On Error GoTo 0
End Function
' ==============================================================================
' 按钮 1：生成 BOM 到 Excel（零弹窗直接导出整个当前总成）
' ==============================================================================
Sub btn_GenBOM_click()
    If Not KCL.CanExecute("ProductDocument,partdocument") Then Exit Sub
    Dim iprd As Object: Set iprd = GetActiveRootProduct()
    If IsNothing(iprd) Then
        MsgBox "未能获取到当前文档的产品根节点，请检查文档状态！", vbExclamation, "提示"
        Exit Sub
    End If
    Dim isCapture As Boolean: isCapture = GetChkState("chk_capture", False)
    Dim isGXFmt As Boolean:   isGXFmt = GetChkState("chk_GXfmt", False)
    CATIA.StartCommand ("* iso")
    If Pdm Is Nothing Then Set Pdm = New Cls_PDM
    Set Pdm.CurrentProduct = iprd
    ' 确保 Excel 工作表对象有效
    If IsNothing(gws) Then
        Set xlm = New Cls_XLM
    Else
        On Error Resume Next
        Dim testName As String: testName = gws.Name
        If Err.Number <> 0 Then
            Err.Clear
            Set xlm = New Cls_XLM
        End If
        On Error GoTo 0
    End If
    Call Cal_Mass
    Dim startRow As Long, colPN As Long, colPic As Long
    Dim bomlns() As Bomline: bomlns = Pdm.ProduceBOM(iprd)
        If Not isGXFmt Then
        startRow = 2: colPN = MapBOM.PN: colPic = 7
        xlm.push2XL_bom ConvertBOM_Standard(bomlns), startRow
    Else
        startRow = 5: colPN = MapGX.PN: colPic = 14
        xlm.push2XL_gxbom ConvertBOM_GX(bomlns), startRow
    End If
    If isCapture Then
        Call CapPrd(iprd)
        Call xlm.push2XL_pic(startRow, colPN, colPic, g_Picpath)
    End If
Cleanup:
    On Error Resume Next
        Set iprd = Nothing
        xlm.xlshow
        If g_Picpath <> "" Then
            KCL.ClearDir (g_Picpath)
            g_Picpath = ""
        End If
        Err.Clear
    On Error GoTo 0
End Sub
' ==============================================================================
' 按钮 2：将当前 Excel BOM 表的修改双向同步回 CATIA 结构树（零弹窗直接同步）
' ==============================================================================
   Sub btn_SyncBOM_click()
    If Not KCL.CanExecute("ProductDocument,partdocument") Then Exit Sub
    Dim iprd As Object: Set iprd = GetActiveRootProduct()
    If IsNothing(iprd) Then
        MsgBox "未能获取到当前文档的产品根节点！", vbExclamation, "提示"
        Exit Sub
    End If
    Dim isSyncInst As Boolean: isSyncInst = GetChkState("chk_syncInst", True)
    If Pdm Is Nothing Then Set Pdm = New Cls_PDM
    Set Pdm.CurrentProduct = iprd
    ' 优先使用当前工具栏持有的全局工作表 gws，若为空再尝试 GetObject 获取外部 Excel
    Dim xlWs As Object
    On Error Resume Next
    If Not IsNothing(gws) Then
        Dim testN As String: testN = gws.Name
        If Err.Number = 0 Then Set xlWs = gws
        Err.Clear
    End If
    If xlWs Is Nothing Then
        Dim xlApp As Object
        Set xlApp = GetObject(, "Excel.Application")
        If Not xlApp Is Nothing Then Set xlWs = xlApp.ActiveSheet
    End If
    On Error GoTo 0
    If xlWs Is Nothing Then
        MsgBox "未检测到打开的 Excel 表格！", vbExclamation, "提示"
        Exit Sub
    End If
    ' 识别表头并选定对应的全局列映射配置
    Dim startRow As Long, curMap As p2col_map
    If Trim$(CStr(xlWs.Cells(1, MapBOM.UID).Value)) = "UID" Then
        startRow = 2: curMap = MapBOM
    ElseIf Trim$(CStr(xlWs.Cells(4, MapGX.UID).Value)) = "UID" Then
        startRow = 5: curMap = MapGX
    Else
        MsgBox "表头校验未通过！当前活动表名：" & xlWs.Name, vbExclamation, "诊断提示"
        Exit Sub
    End If
    Dim uidCol As Long: uidCol = curMap.UID
    Dim lastRow As Long: lastRow = xlWs.Cells(xlWs.rows.count, uidCol).End(-4162).row
    If lastRow < startRow Then
        MsgBox "工作表 [" & xlWs.Name & "] 第 " & uidCol & " 列未读取到数据！", vbExclamation, "诊断提示"
        Exit Sub
    End If
    Dim dictSync As Object: Set dictSync = KCL.InitDic(vbBinaryCompare)
    Dim r As Long, uKey As String
    For r = startRow To lastRow
        uKey = Trim$(CStr(xlWs.Cells(r, uidCol).Value))
        If uKey <> "" And Not dictSync.Exists(uKey) Then
            Dim uInfo As Cls_PropInfo: Set uInfo = New Cls_PropInfo
            uInfo.PN = Trim$(CStr(xlWs.Cells(r, curMap.PN).Value))
            uInfo.Nom = Trim$(CStr(xlWs.Cells(r, curMap.Nom).Value))
            uInfo.Def = Trim$(CStr(xlWs.Cells(r, curMap.Def).Value))
            If curMap.Inst > 0 Then uInfo.Inst = Trim$(CStr(xlWs.Cells(r, curMap.Inst).Value))
            uInfo.Mat = Trim$(CStr(xlWs.Cells(r, curMap.Mat).Value))
            If curMap.Dens > 0 Then uInfo.Dens = Trim$(CStr(xlWs.Cells(r, curMap.Dens).Value))
            If curMap.Thk > 0 Then uInfo.Thk = Trim$(CStr(xlWs.Cells(r, curMap.Thk).Value))
            uInfo.ExcelRow = r
            dictSync.Add uKey, uInfo
        End If
    Next r
    ' 执行全树（包含顶层根节点）一对一双向回写
    Dim resMsg As String
    resMsg = Pdm.SyncBomToCatia(iprd, dictSync, xlWs, uidCol, isSyncInst)
    On Error Resume Next: iprd.Update: On Error GoTo 0
    MsgBox resMsg, vbInformation, "BOM 双向同步结果"
End Sub
' ==============================================================================
' 数据转换函数：Bomline() → 二维数组（自动埋入隐藏的 .UID 锚点）
' ==============================================================================
Private Function ConvertBOM_Standard(data() As Bomline) As Variant
    Dim rowCount As Long: rowCount = UBound(data)
    Dim colCount As Long: colCount = 18
    Dim arr2D As Variant: ReDim arr2D(1 To rowCount, 1 To colCount)
    Dim i As Long
    For i = 1 To rowCount
        With data(i)
            arr2D(i, 1) = i                     ' No. 编号
            arr2D(i, 2) = .level                ' Layout 层级
            arr2D(i, 8) = .Quantity
            arr2D(i, 9) = .mass
            arr2D(i, 14) = .material
            arr2D(i, MapBOM.PN) = .partNumber
            arr2D(i, MapBOM.Nom) = .Nomenclature
            arr2D(i, MapBOM.Def) = .Definition
            arr2D(i, MapBOM.Inst) = .InstanceName
            arr2D(i, MapBOM.Mat) = .material
            arr2D(i, MapBOM.Thk) = .thickness
            arr2D(i, MapBOM.UID) = .UID
            arr2D(i, MapBOM.Dens) = .Density
        End With
    Next i
    ConvertBOM_Standard = arr2D
End Function

Private Function ConvertBOM_GX(data() As Bomline) As Variant
    Dim rowCount As Long: rowCount = UBound(data)
    Dim colCount As Long: colCount = 20
    Dim arr2D As Variant: ReDim arr2D(1 To rowCount, 1 To colCount)
    Dim i As Long
    For i = 1 To rowCount
        With data(i)
            arr2D(i, 1) = i
            arr2D(i, 2) = IIf(.level = 1, 1, "")
            arr2D(i, 3) = IIf(.level = 2, 2, "")
            arr2D(i, 4) = IIf(.level = 3, 3, "")
            arr2D(i, 5) = IIf(.level = 4, 4, "")
            arr2D(i, MapGX.PN) = .partNumber
            arr2D(i, MapGX.Nom) = .Nomenclature
            arr2D(i, MapGX.Def) = .Definition
            arr2D(i, MapGX.Inst) = .InstanceName
            arr2D(i, MapGX.Mat) = .material
            arr2D(i, 15) = .Quantity
            arr2D(i, 16) = "PCS"
            arr2D(i, 17) = .mass * 1000
            arr2D(i, 18) = "Calculated"
            arr2D(i, MapGX.UID) = .UID
        End With
    Next i
    ConvertBOM_GX = arr2D
End Function
