Attribute VB_Name = "ASM_NomOrder"
'{GP:3}
'{Ep:InsNameorder}
'{Caption:实例名排序}
'{ControlTipText: 选择产品后按层级对产品的实例名排序}
'{BackColor:}
'  %UI Label  lblInfo  若需新实例名请输入 #FFFF00
'  %UI TextBox   txt_oName 实例名
'  %UI Button btn_LV  执行：当前层级
'  %UI Button btn_full  执行：全局所有该件

Option Explicit

Private mWD As Cls_DynaWD
Private cnt As Long
Private mName As String
Private Const mdlname As String = "ASM_NomOrder"

Sub InsNameorder()
    If Not KCL.CanExecute("ProductDocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    cnt = 0
    Set mWD = New Cls_DynaWD
    mWD.ShowToolbar mdlname
End Sub

Private Function getSelPrd() As Object
    Set getSelPrd = Nothing
    Dim sel As Selection: Set sel = CATIA.ActiveDocument.Selection
    If sel.count > 0 Then
        On Error Resume Next
        Set getSelPrd = sel.item(1).LeafProduct
        On Error GoTo 0
    End If
    If getSelPrd Is Nothing Then
        Set getSelPrd = KCL.selPrd("请选择要重命名的产品")
    End If
End Function

Private Sub inttext()
    mName = ""
    If mWD Is Nothing Then Exit Sub
    Dim txt As Object: Set txt = mWD.GetCtrlbyname("txt_oName")
    If txt Is Nothing Then Exit Sub
    Dim s As String: s = Trim$(CStr(txt.text))
    If s <> "" And s <> "实例名" Then mName = s
End Sub

Sub btn_LV_click()
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    Dim selPrd As Object: Set selPrd = getSelPrd()
    If selPrd Is Nothing Then Exit Sub
    inttext
    cnt = PDM.RenameInstByPN_Level(selPrd, mName, "00")
    showcnt selPrd.ReferenceProduct.partNumber
End Sub

Sub btn_full_click()
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    Dim selPrd As Object: Set selPrd = getSelPrd()
    If selPrd Is Nothing Then Exit Sub
    Dim mrootPrd As Object: Set mrootPrd = CATIA.ActiveDocument.Product
    inttext
    cnt = PDM.RenameInstByPN_Tree(mrootPrd, selPrd.ReferenceProduct.partNumber, mName, "00")
    showcnt selPrd.ReferenceProduct.partNumber
End Sub

Private Sub showcnt(ByVal targetPN As String)
    If cnt = 0 Then
        MsgBox "未找到零件号 [" & targetPN & "] 的可重命名实例，未执行重命名。", vbInformation, "提示"
    Else
        MsgBox "重命名完成！零件号 [" & targetPN & "]，共处理 " & cnt & " 个实例。", vbInformation, "完成"
    End If
End Sub

