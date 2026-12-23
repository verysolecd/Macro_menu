Attribute VB_Name = "RW_attmgr"
'{GP:1}
'{Ep:AttrManager}
'{Caption:属性管理}
'{ControlTipText: 读取和写入产品属性（悬浮工具栏）}
'{BackColor:}
'  %UI Button btnRead  读取属性
'  %UI Button btnWrite 写回属性
Option Explicit

Private mWD As Cls_DynaWD
Private Const mdlname As String = "RW_attmgr"

Sub AttrManager()
    If Not KCL.CanExecute("ProductDocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    Set mWD = New Cls_DynaWD
    mWD.ShowToolbar mdlname
End Sub

Sub btnRead_click()
    If Not KCL.CanExecute("ProductDocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    If IsNothing(PDM.CurrentProduct) Then setgprd
    ' 每次读取重新确认目标产品，防止切换总成后读取旧缓存
    Dim Prd2Read As Object: Set Prd2Read = PDM.CurrentProduct
    If Prd2Read Is Nothing Then Exit Sub
    Set PDM.CurrentProduct = Prd2Read
    
    If XLM Is Nothing Then Set XLM = New Cls_XLM
    Dim bomlns() As Bomline
    bomlns = PDM.GetReviseItems(Prd2Read)
    XLM.push2XL_rvData bomlns
    Set Prd2Read = Nothing
End Sub

Sub btnWrite_click()
    If Not KCL.CanExecute("ProductDocument") Then Exit Sub
    On Error GoTo ErrorHandler
    
    ' 1. 动态获取当前激活的 Excel 表格（支持保存关闭后重新打开写回）
    Dim xlWs As Object
    On Error Resume Next
    Dim extApp As Object: Set extApp = GetObject(, "Excel.Application")
    If Not extApp Is Nothing Then
        Set xlWs = extApp.ActiveSheet
        Set xlApp = extApp
        Set gws = xlWs
    End If
    On Error GoTo ErrorHandler
    
    If xlWs Is Nothing Then
        MsgBox "未检测到打开的 Excel 属性修订表！", vbExclamation, "提示"
        Exit Sub
    End If
    
    If XLM Is Nothing Then Set XLM = New Cls_XLM
    If Trim$(CStr(xlWs.Cells(1, MapRV.UID).Value)) <> "UID" Then
        MsgBox "当前工作表 [" & xlWs.Name & "] 不是有效的属性修订表（缺少 UID 列）！", vbExclamation, "校验失败"
        Exit Sub
    End If
    
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    Dim prd2rv As Object: Set prd2rv = PDM.CurrentProduct
    If prd2rv Is Nothing Then Set prd2rv = CATIA.ActiveDocument.Product
    
    ' 2. 一次性整块读入内存二维数组，消除逐格 COM 通信
    Dim uidCol As Long: uidCol = MapRV.UID
    Dim lastRow As Long: lastRow = xlWs.Cells(xlWs.rows.count, uidCol).End(xlUp).row
    If lastRow < 2 Then Exit Sub
    
    Dim rawArr As Variant: rawArr = xlWs.Range(xlWs.Cells(2, 1), xlWs.Cells(lastRow, uidCol)).Value
    Dim dictSync As Object: Set dictSync = KCL.InitDic(vbBinaryCompare)
    Dim r As Long, uid_value As String
    
    For r = 1 To UBound(rawArr, 1)
        uid_value = Trim$(CStr(rawArr(r, uidCol)))
        If uid_value <> "" And Not dictSync.Exists(uid_value) Then
            Dim prop2rv As Cls_PropInfo: Set prop2rv = New Cls_PropInfo
            prop2rv.pn = Trim$(CStr(rawArr(r, MapRV.pn)))
            prop2rv.nom = Trim$(CStr(rawArr(r, MapRV.nom)))
            prop2rv.def = Trim$(CStr(rawArr(r, MapRV.def)))
            prop2rv.inst = Trim$(CStr(rawArr(r, MapRV.inst)))
            prop2rv.mat = Trim$(CStr(rawArr(r, MapRV.mat)))
            prop2rv.dens = Trim$(CStr(rawArr(r, MapRV.dens)))
            prop2rv.xlrow_rv = r + 1
            dictSync.Add uid_value, prop2rv
        End If
    Next r
    
    Dim resMsg As String
    resMsg = PDM.SyncBomToCatia(prd2rv, dictSync, xlWs, uidCol, False)
    MsgBox resMsg, vbInformation, "属性写回结果"
    Exit Sub

ErrorHandler:
    MsgBox "属性写回异常：" & Err.Description, vbCritical, "错误"
End Sub

