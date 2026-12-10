Attribute VB_Name = "RW_3initme"
'{GP:1}
'{Ep:iniThis}
'{Caption:初始化模板}
'{ControlTipText:将选择的产品和子产品文档按模板格式化}
'{BackColor:1229803}
Option Explicit

Private Const mdlname As String = "RW_3initme"

Sub iniThis()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    
    Set g_allPN = KCL.InitDic(vbTextCompare)
    
    ' 1. 单零件文档直接初始化
    If KCL.checkDocType("PartDocument") Then
        Call initPrtdoc(CATIA.ActiveDocument)
        MsgBox "零件模板已经应用！", vbInformation, "提示"
        Exit Sub
    End If
    
    ' 2. 装配体文档每次重新确认目标产品（防止复用旧缓存）
    Dim iprd As Object: Set iprd = KCL.defPrd()
    If iprd Is Nothing Then Exit Sub
    Set PDM.CurrentProduct = iprd
    
    On Error Resume Next
    Err.Clear
    Call recurInitPrd(iprd)
    g_allPN.RemoveAll
    
    If Err.Number = 0 Then
        MsgBox "零件模板已经应用！", vbInformation, "提示"
    Else
        MsgBox "至少一个参数创建错误，请检查 License 或只读权限！" & vbCrLf & Err.Description, vbExclamation, "提示"
    End If
    On Error GoTo 0
End Sub

Private Sub initPrtdoc(ByVal doc As Object)
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    Dim iprd As Object: Set iprd = doc.Product
    Call PDM.initPrd(iprd)
End Sub

Private Sub recurInitPrd(ByVal oprd As Object)
    Dim pn As String: pn = oprd.ReferenceProduct.partNumber
    If Not g_allPN.Exists(pn) Then
        g_allPN.Add pn, 1
        Call PDM.initPrd(oprd)
    End If
    
    Dim children As Products: Set children = oprd.Products
    Dim i As Long
    For i = 1 To children.count
        Call recurInitPrd(children.item(i))
    Next i
End Sub

