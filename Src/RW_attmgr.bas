'{GP:1}
'{Ep:AttrManager}
'{Caption:属性管理}
'{ControlTipText: 读取和写入产品属性（悬浮工具栏）}
'{BackColor:}
'  %UI Label  lblInfo  属性管理工具 #FFFF00
'  %UI Button btnRead  读取属性
'  %UI Button btnWrite 写回属性
Option Explicit
Private mWD As Cls_DynaWD
Private Const mdlname As String = "RW_attmgr"
' === 入口：显示悬浮工具栏 ===
Sub AttrManager()
    If Not KCL.CanExecute("ProductDocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    '==生成UItoolbar===================
    Set mWD = New Cls_DynaWD
    mWD.ShowToolbar mdlname
End Sub
' === 读取属性：从CATIA读取到Excel ===
Sub btnRead_click()
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    If PDM.CurrentProduct Is Nothing Then Set PDM.CurrentProduct = KCL.defPrd()
    Dim Prd2Read As Object
    Set Prd2Read = PDM.CurrentProduct
    If Not Prd2Read Is Nothing Then
        If gws Is Nothing Then Set XLM = New Cls_XLM
        Dim bomlns() As Bomline
        bomlns = PDM.GetReviseItems(Prd2Read)
        XLM.push2XL_rvData bomlns
        xlApp.Visible = True
    End If
    Set Prd2Read = Nothing
End Sub
Sub btnWrite_click()
    On Error GoTo ErrorHandler
    If gws Is Nothing Then
        Err.Description = "Excel错误，请先读取属性"
        Err.Raise vbObjectError + 1
    End If
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    If PDM.CurrentProduct Is Nothing Then Exit Sub
    
    Dim prd2rv As Object: Set prd2rv = PDM.CurrentProduct
    Dim lastRow As Long: lastRow = gws.Cells(gws.rows.count, MapRV.UID).End(xlUp).row
    If lastRow < 2 Then Exit Sub
    
    Dim dictSync As Object: Set dictSync = KCL.InitDic(vbBinaryCompare)
    Dim r As Long, uid_value As String
    Dim prop2rv As Cls_PropInfo
    
    For r = 2 To lastRow
        uid_value = Trim$(CStr(gws.Cells(r, MapRV.UID).Value))
        If uid_value <> "" And Not dictSync.Exists(uid_value) Then
            Set prop2rv = New Cls_PropInfo
            prop2rv.pn = Trim$(CStr(gws.Cells(r, MapRV.pn).Value))
            prop2rv.nom = Trim$(CStr(gws.Cells(r, MapRV.nom).Value))
            prop2rv.def = Trim$(CStr(gws.Cells(r, MapRV.def).Value))
            prop2rv.inst = Trim$(CStr(gws.Cells(r, MapRV.inst).Value))
            prop2rv.mat = Trim$(CStr(gws.Cells(r, MapRV.mat).Value))
            prop2rv.dens = Trim$(CStr(gws.Cells(r, MapRV.dens).Value))
            prop2rv.xlrow_rv = r
            dictSync.Add uid_value, prop2rv
        End If
    Next r
    ' 复用全树同步引擎（syncInstName 设为 False，优先保留用户在“更改实例名”列输入的自定义名称）
    Dim resMsg As String
    resMsg = PDM.SyncBomToCatia(prd2rv, dictSync, gws, MapRV.UID, False)
    Set prd2rv = Nothing
    MsgBox resMsg, vbInformation, "属性写回结果"
    Exit Sub

ErrorHandler:
    MsgBox Err.Description, vbCritical
    Err.Clear
End Sub
