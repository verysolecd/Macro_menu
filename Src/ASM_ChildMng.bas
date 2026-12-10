Attribute VB_Name = "ASM_ChildMng"
'------宏信息---------------------------------
'{GP:3}
'{EP:ChildMng}
'{Caption:子产品管理}
'{ControlTipText: 复制黏贴和删除子产品}
'{BackColor:}
'------控件信息------------------------------
' %UI Label lbL_jpzcs  键盘造车手出品
' %UI Label lbL_tip 点击功能后,依次选择源产品→目标产品
' %UI Button btn_leafcopy 复制所有leaf
' %UI Button btn_copy 复制后黏贴
' %UI Button btn_delete 删除子件
' %UI Button btn_cancel 取消

Option Explicit
Private mWD As Cls_DynaWD
Private msel As Object
Private mdoc As Object
Private Const mdlname As String = "ASM_ChildMng"

Sub ChildMng()
    If Not KCL.CanExecute("ProductDocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    initmVar
    Set mWD = New Cls_DynaWD
    mWD.ShowToolbar mdlname
End Sub

Private Sub initmVar()
    Set mdoc = CATIA.ActiveDocument
    Set msel = mdoc.Selection
End Sub

Sub btn_copy_click()
    initmVar
    Dim imsg As String, filter(0)
    msel.Clear
    On Error GoTo ErrorHandler
    Call KCL.CATquick(False)
    
    imsg = "请先点击选择源父产品，再点击选择目标父产品"
    filter(0) = "Product"
    Dim sourcePrd As Object: Set sourcePrd = KCL.SelectItem(imsg, filter)
    If sourcePrd Is Nothing Then GoTo SafeExit
    
    Dim children As Products: Set children = sourcePrd.Products
    If children.count = 0 Then
        MsgBox "所选产品下没有子件！", vbInformation, "提示"
        GoTo SafeExit
    End If
    
    Dim i As Long
    For i = 1 To children.count
        msel.Add children.item(i)
    Next i
    msel.Copy
    msel.Clear
    
    imsg = "请点击选择目标父产品"
    Dim targetPrd As Object: Set targetPrd = KCL.SelectItem(imsg, filter)
    If Not targetPrd Is Nothing Then
        msel.Add targetPrd
        msel.Paste
    End If

SafeExit:
    msel.Clear
    Call KCL.CATquick(True)
    Exit Sub

ErrorHandler:
    Call KCL.CATquick(True)
    MsgBox "CATIA 程序错误：" & Err.Description, vbCritical
End Sub

Sub btn_delete_click()
    initmVar
    msel.Clear
    Dim imsg As String, filter(0)
    imsg = "请选择要清空子件的父级产品"
    filter(0) = "Product"
    Dim isel As Object: Set isel = KCL.SelectItem(imsg, filter)
    If isel Is Nothing Then Exit Sub
    
    Dim children As Products: Set children = isel.Products
    If children.count = 0 Then
        MsgBox "该产品下没有子件！", vbInformation, "提示"
        Exit Sub
    End If
    
    Dim i As Long
    For i = 1 To children.count
        msel.Add children.item(i)
    Next i
    
    imsg = "将删除 [" & isel.ReferenceProduct.partNumber & " / " & isel.Name & "] 下的所有子产品，您确认吗？"
    If MsgBox(imsg, vbYesNo + vbExclamation, "删除确认") = vbYes Then
        On Error Resume Next
        msel.Delete
        msel.Clear
        On Error GoTo 0
    Else
        msel.Clear
    End If
End Sub

Sub btn_leafcopy_click()
    initmVar
    Dim imsg As String, filter(0)
    msel.Clear
    On Error GoTo ErrorHandler
    Call KCL.CATquick(False)
    
    imsg = "请先点击选择源父产品，再点击选择目标父产品"
    filter(0) = "Product"
    Dim sourcePrd As Object: Set sourcePrd = KCL.SelectItem(imsg, filter)
    If sourcePrd Is Nothing Then GoTo SafeExit
    
    msel.Add sourcePrd
    msel.Search "CATProductSearch.Part,sel"
    If msel.count = 0 Then
        MsgBox "未搜索到底层零件（Leaf）！", vbInformation, "提示"
        GoTo SafeExit
    End If
    msel.Copy
    msel.Clear
    
    imsg = "请点击选择目标父产品"
    Dim targetPrd As Object: Set targetPrd = KCL.SelectItem(imsg, filter)
    If Not targetPrd Is Nothing Then
        msel.Add targetPrd
        msel.Paste
    End If

SafeExit:
    msel.Clear
    Call KCL.CATquick(True)
    Exit Sub

ErrorHandler:
    Call KCL.CATquick(True)
    MsgBox "CATIA 程序错误：" & Err.Description, vbCritical
End Sub

Sub btn_cancel_click()
    On Error Resume Next
    If Not mWD Is Nothing Then Set mWD = Nothing
    On Error GoTo 0
End Sub

