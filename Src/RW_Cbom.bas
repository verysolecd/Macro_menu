Attribute VB_Name = "RW_Cbom"
'------宏信息-----------------------------------------------------
'{GP:1}
'{Ep:cBom}
'{Caption:BOM管理}
'{ControlTipText:一键生成BOM(标准/GX格式)及Excel修改双向同步回CATIA}
'{BackColor:16744703}
'------弹窗控件----------------------------------------------------
' %UI Label lbL_jpzcs  键盘造车手出品 #FFFF00
' %UI CheckBox chk_capture   附带产品截图
' %UI CheckBox chk_GXfmt      是否GX格式
' %UI CheckBox chk_syncInst   回写时排序实例名
' %UI Button btn_GenBOM       生成BOM到Excel   #1e88e5
' %UI Button btn_SyncBOM      回写修改到结构树 #009688
Option Explicit

Private mWD As Cls_DynaWD
Private Const mdlname As String = "RW_Cbom"

' 主入口：启动非模态悬浮工具栏
Sub cBom()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    Set mWD = New Cls_DynaWD
    mWD.ShowToolbar mdlname
End Sub

' ==============================================================================
' 按钮 1：生成 BOM 到 Excel
' ==============================================================================
Sub btn_GenBOM_click()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    Dim iprd As Object: Set iprd = GetActiveRootProduct()
    If iprd Is Nothing Then Exit Sub
    
    Dim isCapture As Boolean: isCapture = GetChkState("chk_capture", False)
    Dim isGXFmt As Boolean:   isGXFmt = GetChkState("chk_GXfmt", False)

    If PDM Is Nothing Then Set PDM = New Cls_PDM
    If XLM Is Nothing Then Set XLM = New Cls_XLM
    Set PDM.CurrentProduct = iprd
    
    ' 1. 更新质量并采集 BOM 数据
    'Call Cal_Mass
    Dim bomlns() As Bomline: bomlns = PDM.ProduceBOM(iprd)
    
    ' 2. 导出到 Excel（转换与排版完全交由 Cls_XLM 自治）
    Dim startRow As Long, colPN As Long, colPic As Long
    If Not isGXFmt Then
        startRow = 2: colPN = MapBOM.pn: colPic = 7
        XLM.push2XL_bom bomlns, startRow
    Else
        startRow = 5: colPN = MapGX.pn: colPic = 14
        XLM.push2XL_gxbom bomlns, startRow
    End If
        

    ' 3. 按需批量插入截图
    If isCapture Then
        CATIA.StartCommand "* iso"
        Call CapPrd(iprd)
        XLM.push2XL_pic startRow, colPN, colPic, g_Picpath
        If g_Picpath <> "" Then KCL.ClearDir (g_Picpath): g_Picpath = ""
    End If
    
    XLM.xlshow
End Sub

' ==============================================================================
' 按钮 2：Excel 修改双向同步回 CATIA（全内存数组极速读取）
' ==============================================================================
Sub btn_SyncBOM_click()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    Dim iprd As Object: Set iprd = GetActiveRootProduct()
    If iprd Is Nothing Then Exit Sub
    
    ' 1. 锁定当前用户正在查看的 Excel 活动表
    Dim xlWs As Object: Set xlWs = GetActiveExcelSheet()
    If xlWs Is Nothing Then
        MsgBox "未检测到打开的 Excel 表格！", vbExclamation, "提示"
        Exit Sub
    End If
    
    If XLM Is Nothing Then Set XLM = New Cls_XLM
    
    ' 2. 自动识别模板类型（标准 BOM 或 GX 格式）
    Dim startRow As Long, curMap As p2col_map
    If Trim$(CStr(xlWs.Cells(1, MapBOM.UID).Value)) = "UID" Then
        startRow = 2: curMap = MapBOM
    ElseIf Trim$(CStr(xlWs.Cells(4, MapGX.UID).Value)) = "UID" Then
        startRow = 5: curMap = MapGX
    Else
        MsgBox "工作表 [" & xlWs.Name & "] 表头校验未通过！", vbExclamation, "诊断提示"
        Exit Sub
    End If
    
    ' 3. 一次性将整个表格读入内存二维数组（避免逐格 COM 通信）
    Dim uidCol As Long: uidCol = curMap.UID
    Dim lastRow As Long: lastRow = xlWs.Cells(xlWs.rows.count, uidCol).End(xlUp).row
    If lastRow < startRow Then
        MsgBox "工作表 [" & xlWs.Name & "] 未读取到有效数据行！", vbExclamation, "提示"
        Exit Sub
    End If
    
    Dim maxCol As Long: maxCol = xlWs.Cells(startRow - 1, xlWs.Columns.count).End(xlToLeft).Column
    If maxCol < uidCol Then maxCol = uidCol
    Dim rawArr As Variant: rawArr = xlWs.Range(xlWs.Cells(startRow, 1), xlWs.Cells(lastRow, maxCol)).Value
    
    ' 4. 在纯内存中构建同步映射字典
    Dim dictSync As Object: Set dictSync = KCL.InitDic(vbBinaryCompare)
    Dim r As Long, uidVal As String
    For r = 1 To UBound(rawArr, 1)
        uidVal = Trim$(CStr(rawArr(r, uidCol)))
        If uidVal <> "" And Not dictSync.Exists(uidVal) Then
            Dim info As Cls_PropInfo: Set info = New Cls_PropInfo
            info.pn = Trim$(CStr(rawArr(r, curMap.pn)))
            info.nom = Trim$(CStr(rawArr(r, curMap.nom)))
            info.def = Trim$(CStr(rawArr(r, curMap.def)))
            info.mat = Trim$(CStr(rawArr(r, curMap.mat)))
            If curMap.dens > 0 Then info.dens = Trim$(CStr(rawArr(r, curMap.dens)))
            If curMap.thk > 0 Then info.thk = Trim$(CStr(rawArr(r, curMap.thk)))
            info.xlrow_rv = startRow + r - 1
            dictSync.Add uidVal, info
        End If
    Next r
    
    ' 5. 执行全树同步并提示结果
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    Dim isSyncInst As Boolean: isSyncInst = GetChkState("chk_syncInst", False)
    Dim resMsg As String: resMsg = PDM.SyncBomToCatia(iprd, dictSync, xlWs, uidCol, isSyncInst)
    MsgBox resMsg, vbInformation, "BOM 双向同步结果"
End Sub

' ==============================================================================
' 私有辅助函数（高度内聚）
' ==============================================================================
Private Function GetChkState(ByVal ctrlName As String, Optional ByVal defVal As Boolean = False) As Boolean
    GetChkState = defVal
    If mWD Is Nothing Then Exit Function
    On Error Resume Next
    Dim chk As Object: Set chk = mWD.GetCtrlbyname(ctrlName)
    If Not chk Is Nothing Then GetChkState = CBool(chk.Value)
    On Error GoTo 0
End Function

Private Function GetActiveRootProduct() As Object
    On Error Resume Next
    If CATIA.Documents.count > 0 Then Set GetActiveRootProduct = CATIA.ActiveDocument.Product
    On Error GoTo 0
    If GetActiveRootProduct Is Nothing Then
        MsgBox "未能获取到当前文档的产品根节点，请检查文档状态！", vbExclamation, "提示"
    End If
End Function

Private Function GetActiveExcelSheet() As Object
    On Error Resume Next
    Dim extApp As Object: Set extApp = GetObject(, "Excel.Application")
    If Not extApp Is Nothing Then
        Set GetActiveExcelSheet = extApp.ActiveSheet
        Set xlApp = extApp
        Set gws = GetActiveExcelSheet
    End If
    On Error GoTo 0
End Function

