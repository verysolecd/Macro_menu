Attribute VB_Name = "OTH_designlog"
'Attribute VB_Name = "OTH_designlog"
'{GP:}
'{Ep:designlog}
'{Caption:设计日志更新}
'{ControlTipText:选择要被读取或修改的产品}
'{BackColor:16744703}

Option Explicit
Private Const mdlname As String = "OTH_designlog"
Sub designlog()
    If Not KCL.CanExecute("ProductDocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    On Error Resume Next
    Dim oprd:  Set oprd = rootPrd
    If IsNothing(oprd) Then Exit Sub
    On Error GoTo 0
    Dim str1: str1 = rootPrd.DescriptionRef
    Dim tm: tm = KCL.timestamp("i")
    Dim imsg
     imsg = "请简短描述本次更新的设计内容"
        str1 = str1 & vbCrLf & KCL.getuserInput(imsg)
        rootPrd.DescriptionRef = str1
End Sub






