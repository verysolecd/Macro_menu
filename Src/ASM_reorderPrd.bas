Attribute VB_Name = "ASM_reorderPrd"
'Attribute VB_Name = "sample_ReOrder_Product"
'{GP:3}
'{Ep:reorderPrds}
'{Caption:产品排序}
'{ControlTipText:产品排序}
'{BackColor: }
Option Explicit
Private Const mdlname As String = "ASM_reorderPrd"

Sub reorderPrds()
    If Not KCL.CanExecute("ProductDocument") Then Exit Sub
     If PDM Is Nothing Then Set PDM = New Cls_PDM
     Dim imsg$
     Dim mPrd As Product
    If PDM.CurrentProduct Is Nothing Then Set PDM.CurrentProduct = KCL.defPrd
    On Error Resume Next
        Set mPrd = PDM.CurrentProduct
    On Error GoTo 0
    If IsNothing(mPrd) Then Exit Sub
       imsg = "被操作产品是" & PDM.CurrentProduct.partNumber
    MsgBox imsg
    Dim Pros As Products
    Set Pros = mPrd.Products
    If Pros.count < 2 Then Exit Sub
    
    ' 获取按 PartNumber 排序后的实例名称列表
    Dim names As Object
    Set names = Get_SortedNamesByPartNumber(Pros)
    
    ' 若当前已经有序，直接退出避免无意义的剪切粘贴
    If IsAlreadySorted(Pros, names) Then Exit Sub
    
    ' 备份装配约束粘贴模式
    Dim AssyMode As AsmConstraintSettingAtt
    Set AssyMode = CATIA.SettingControllers.item("CATAsmConstraintSettingCtrl")
    Dim OriginalMode As CatAsmPasteComponentMode
    OriginalMode = AssyMode.PasteComponentMode
    
    On Error GoTo ErrHandler
    
    ' 冻结刷新与弹窗以提升执行速度
    KCL.CatiaFreeze True
    AssyMode.PasteComponentMode = catPasteWithCstOnCopyAndCut
    
    Dim sel As Selection
    Set sel = CATIA.ActiveDocument.Selection
    sel.Clear
    
    ' 按排好序的顺序一次性加入选择集（使用索引循环避开 64 位遍历兼容性问题）
    Dim i As Long
    For i = 0 To names.count - 1
        sel.Add Pros.item(CStr(names(i)))
    Next
    
    ' 执行一次批量剪切与粘贴
    sel.Cut
    With sel
        .Clear
        .Add mPrd
        .Paste
        .Clear
    End With
    
    mPrd.Update

Cleanup:
    ' 无论正常结束还是发生异常，均安全恢复原始系统设置
    AssyMode.PasteComponentMode = OriginalMode
    KCL.CatiaFreeze False
    Exit Sub

ErrHandler:
    MsgBox "产品排序时发生错误: " & Err.Description, vbExclamation, mdlname
    Resume Cleanup
End Sub

' 按 PartNumber 升序排序（PartNumber 相同时按实例名升序），返回实例名称列表
Private Function Get_SortedNamesByPartNumber(ByVal Pros As Products) As Object
    Dim sortLst As Object
    Set sortLst = KCL.Initlst()
    
    Dim Pro As Product
    For Each Pro In Pros
        sortLst.Add Pro.partNumber & vbTab & Pro.Name
    Next
    sortLst.Sort
    
    Dim resLst As Object
    Set resLst = KCL.Initlst()
    
    ' 使用索引循环读取 ArrayList，避免 64 位 VBA 下 For Each 报 Automation 类型错误
    Dim i As Long
    Dim parts() As String
    For i = 0 To sortLst.count - 1
        parts = Split(CStr(sortLst(i)), vbTab)
        resLst.Add parts(1)
    Next
    
    Set Get_SortedNamesByPartNumber = resLst
End Function

' 检查当前结构树是否已按目标顺序排列
Private Function IsAlreadySorted(ByVal Pros As Products, ByVal sortedNames As Object) As Boolean
    Dim i As Long
    For i = 1 To Pros.count
        If Pros.item(i).Name <> CStr(sortedNames(i - 1)) Then
            IsAlreadySorted = False
            Exit Function
        End If
    Next
    IsAlreadySorted = True
End Function

