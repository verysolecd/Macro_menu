'{GP:6}
'{Ep:designlog}
'{Caption:设计日志更新}
'{ControlTipText:选择要被读取或修改的产品}
'{BackColor:16744703}


'%Title 设计日志更新
' %UI @V Label    lbl_old   已有设计日志:
' %UI @V TextBox  txt_old   [暂无历史记录] #F0F0F0
' %UI @V Label    lbl_new   本次更新描述:
' %UI @V TextBox  txt_new   // 请简短描述本次更新的设计内容
' %UI @V CheckBox chk_tm    自动附加时间戳 [True]
' %UI @V Button   btncancel 取消
' %UI @H Button   btnOK     确认更新

Option Explicit
Private Const mdlname As String = "OTH_designlog"

Sub designlog()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    
    Dim oprd As Object
    Set oprd = CATIA.ActiveDocument.Product
    If oprd Is Nothing Then Exit Sub

    ' 1. 读取当前已有日志并加载动态弹窗配置
    Dim oldLog As String
    oldLog = Trim$(oprd.DescriptionRef)
    
    Dim oWD As Cls_DynaWD
    Set oWD = KCL.new_spWD(mdlname)
    
    ' 动态将历史日志填入 txt_old（若为空则保留默认提示）
    If oldLog <> "" Then
        oWD.getUIcfgfromModDEC mdlname
        ' 在 Show 之前通过修改配置或直接用代码追加展示历史内容
        Set oWD = KCL.new_spWD()
        oWD.Title = "设计日志更新 - " & oprd.partNumber
        oWD.AddUIElement "Label", "lbl_old", "已有设计日志:"
        oWD.AddUIElement "TextBox", "txt_old", "", "", oldLog, "V", "当前产品的 DescriptionRef 历史记录"
        oWD.AddUIElement "Label", "lbl_new", "本次更新描述:"
        oWD.AddUIElement "TextBox", "txt_new", "", "", "", "V", "请简短描述本次更新的设计内容"
        oWD.AddUIElement "CheckBox", "chk_tm", "自动附加时间戳", "", True, "V"
        oWD.AddUIElement "Button", "btncancel", "取消", "", Empty, "V"
        oWD.AddUIElement "Button", "btnOK", "确认更新", "", Empty, "H"
    End If

    ' 2. 弹出模态窗口并回收结果
    Dim res As Object
    Set res = oWD.Results
    If res("btn_clicked") <> "btnOK" Then GoTo Cleanup

    ' 3. 校验输入并写入 DescriptionRef
    Dim newEntry As String
    newEntry = Trim$(CStr(res("txt_new")))
    If newEntry = "" Then
        oWD.Alert "未输入任何更新内容，设计日志未修改！", "提示"
        GoTo Cleanup
    End If

    If res("chk_tm") Then
        newEntry = "[" & KCL.timestamp("i") & "] " & newEntry
    End If

    If oldLog = "" Then
        oprd.DescriptionRef = newEntry
    Else
        oprd.DescriptionRef = oldLog & vbCrLf & newEntry
    End If

Cleanup:
    Set res = Nothing
    Set oWD = Nothing
    Set oprd = Nothing
End Sub











''Attribute VB_Name = "OTH_designlog"
''{GP:}
''{Ep:designlog}
''{Caption:设计日志更新}
''{ControlTipText:选择要被读取或修改的产品}
''{BackColor:16744703}
'
'Option Explicit
'Private Const mdlname As String = "OTH_designlog"
'Sub designlog()
'    If Not KCL.CanExecute("ProductDocument") Then Exit Sub
'    If PDM Is Nothing Then Set PDM = New Cls_PDM
'    On Error Resume Next
'    Dim oprd:  Set oprd = rootPrd
'    If IsNothing(oprd) Then Exit Sub
'    On Error GoTo 0
'    Dim str1: str1 = rootPrd.DescriptionRef
'    Dim tm: tm = KCL.timestamp("i")
'    Dim imsg
'     imsg = "请简短描述本次更新的设计内容"
'        str1 = str1 & vbCrLf & KCL.getuserInput(imsg)
'        rootPrd.DescriptionRef = str1
'End Sub
'
'
'
'
'
'
