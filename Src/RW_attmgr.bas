Attribute VB_Name = "RW_attmgr"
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
    If Pdm Is Nothing Then Set Pdm = New Cls_PDM
    '==生成UItoolbar===================
    Set mWD = New Cls_DynaWD
    mWD.ShowToolbar mdlname
End Sub
' === 读取属性：从CATIA读取到Excel ===
Sub btnRead_click()
    If Pdm Is Nothing Then Set Pdm = New Cls_PDM
    If Pdm.CurrentProduct Is Nothing Then Set Pdm.CurrentProduct = KCL.defPrd()
    Dim Prd2Read As Object
    Set Prd2Read = Pdm.CurrentProduct
    If Not Prd2Read Is Nothing Then
        If gws Is Nothing Then Set xlm = New Cls_XLM
        Dim bomlns() As Bomline
        bomlns = Pdm.GetReviseItems(Prd2Read)
        xlm.push2XL_rvData bomlns
        xlApp.Visible = True
    End If
    Set Prd2Read = Nothing
End Sub
'' === 写回属性：从Excel写回CATIA ===
'Sub btnWrite_click()
'    On Error GoTo ErrorHandler
'    If xlm Is Nothing Then
'        Err.Description = "excel错误，请先读取属性"
'        Err.Raise vbObjectError + 1
'    End If
'    If Pdm Is Nothing Then Set Pdm = New Cls_PDM
'    If Pdm.CurrentProduct Is Nothing Then Exit Sub
'    Dim prd2rv As Object
'    Set prd2rv = Pdm.CurrentProduct
'    prd2rv.ApplyWorkMode (3)
'    Dim oData As Variant
'    oData = xlm.extract_ary
'    Dim i As Long, origPN As String
'    For i = 2 To UBound(oData, 1) ' 从第 2 行开始，直接跳过标题行
'       Dim uInfo As Cls_PropInfo: Set uInfo = New Cls_PropInfo
'        uInfo.PN = Trim$(CStr(oData(i, MapRV.PN)))
'        uInfo.Nom = Trim$(CStr(oData(i, MapRV.Nom)))
'        uInfo.Def = Trim$(CStr(oData(i, MapRV.Def)))
'        uInfo.Inst = Trim$(CStr(oData(i, MapRV.Inst)))
'        uInfo.Mat = Trim$(CStr(oData(i, MapRV.Mat)))
'        uInfo.Dens = Trim$(CStr(oData(i, MapRV.Dens)))
'        uInfo.ExcelRow = i
'        If i = 2 Then
'            ' 第二行修改子总成（根产品，全局唯一，允许改实例名）
'            Call Pdm.modatt(prd2rv, uInfo)
'        Else
'            ' 其他修改子产品：按原始PN（写入列 - 1）联动写入
'            origPN = Trim$(CStr(oData(i, MapRV.PN - 1)))
'            Call Pdm.modattByPN(origPN, uInfo)
'        End If
'    Next i
'    Set prd2rv = Nothing
'    MsgBox "已经修改产品", vbInformation
'    Exit Sub
'ErrorHandler:
'    MsgBox Err.Description, vbCritical
'    Err.Clear
'End Sub

Sub btnWrite_click()
    On Error GoTo ErrorHandler
    If gws Is Nothing Then
        Err.Description = "Excel错误，请先读取属性"
        Err.Raise vbObjectError + 1
    End If
    If Pdm Is Nothing Then Set Pdm = New Cls_PDM
    If Pdm.CurrentProduct Is Nothing Then Exit Sub
    
    Dim prd2rv As Object: Set prd2rv = Pdm.CurrentProduct
    Dim lastRow As Long: lastRow = gws.Cells(gws.rows.count, MapRV.UID).End(xlUp).row
    If lastRow < 2 Then Exit Sub
    
    Dim dictSync As Object: Set dictSync = KCL.InitDic(vbBinaryCompare)
    Dim r As Long, uKey As String, uInfo As Cls_PropInfo
    
    For r = 2 To lastRow
        uKey = Trim$(CStr(gws.Cells(r, MapRV.UID).Value))
        If uKey <> "" And Not dictSync.Exists(uKey) Then
            Set uInfo = New Cls_PropInfo
            uInfo.PN = Trim$(CStr(gws.Cells(r, MapRV.PN).Value))
            uInfo.Nom = Trim$(CStr(gws.Cells(r, MapRV.Nom).Value))
            uInfo.Def = Trim$(CStr(gws.Cells(r, MapRV.Def).Value))
            uInfo.Inst = Trim$(CStr(gws.Cells(r, MapRV.Inst).Value))
            uInfo.Mat = Trim$(CStr(gws.Cells(r, MapRV.Mat).Value))
            uInfo.Dens = Trim$(CStr(gws.Cells(r, MapRV.Dens).Value))
            uInfo.ExcelRow = r
            dictSync.Add uKey, uInfo
        End If
    Next r
    
    ' 复用全树同步引擎（syncInstName 设为 False，优先保留用户在“更改实例名”列输入的自定义名称）
    Dim resMsg As String
    resMsg = Pdm.SyncBomToCatia(prd2rv, dictSync, gws, MapRV.UID, False)
    Set prd2rv = Nothing
    MsgBox resMsg, vbInformation, "属性写回结果"
    Exit Sub

ErrorHandler:
    MsgBox Err.Description, vbCritical
    Err.Clear
End Sub

