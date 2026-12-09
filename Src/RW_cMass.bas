'{GP:1}
'{Ep:Cal_Mass_m}
'{Caption:迭代重量}
'{ControlTipText:选择要被读取或修改的产品}
'{BackColor:}
'  %UI Label  lblInfo  请选择操作：
'  %UI Button btna  更新重量
'  %UI Button btnb 更新LV2重量
Option Explicit

Private mWD As Cls_DynaWD
Private Const mdlname As String = "RW_cMass"

Sub Cal_Mass_m()
    If Not KCL.CanExecute("ProductDocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    Set mWD = New Cls_DynaWD
    mWD.ShowToolbar mdlname
End Sub

Sub btna_click()
    On Error Resume Next
    Err.Clear
    Cal_Mass
    If Err.Number <> 0 Then
        MsgBox "程序错误，请确认零件模板是否应用：" & Err.Description, vbCritical
    Else
        MsgBox "重量已计算！", vbInformation
    End If
    On Error GoTo 0
End Sub

Sub btnb_click()
    L2Mass
    MsgBox "LV2重量已计算！", vbInformation
End Sub

Public Sub Cal_Mass()
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    If PDM.CurrentProduct Is Nothing Then Set PDM.CurrentProduct = KCL.defPrd()
    If Not PDM.CurrentProduct Is Nothing Then
        PDM.Assmass PDM.CurrentProduct
    End If
End Sub

Sub L2Mass()
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    If PDM.CurrentProduct Is Nothing Then Set PDM.CurrentProduct = KCL.defPrd()
    If Not PDM.CurrentProduct Is Nothing Then
        Call LV2_Mass(PDM.CurrentProduct, 1)
    End If
End Sub

Private Function LV2_Mass(ByVal oprd As Object, ByVal Lv As Long) As Double
    Dim total As Double: total = 0
    On Error Resume Next
    If Lv <= 3 Then
        Dim children As Products: Set children = oprd.Products
        If children.count > 0 Then
            Dim i As Long
            For i = 1 To children.count
                total = total + LV2_Mass(children.item(i), Lv + 1)
            Next i
            oprd.ReferenceProduct.UserRefProperties.item("Mass").Value = total
        Else
            total = val(oprd.ReferenceProduct.UserRefProperties.item("Mass").Value)
        End If
    Else
        total = val(oprd.ReferenceProduct.UserRefProperties.item("Mass").Value)
    End If
    On Error GoTo 0
    LV2_Mass = total
End Function
