Attribute VB_Name = "ASM_3LocalSave"
'------宏信息-----------------------------------------------------
'{GP:3}
'{EP:Localsave}
'{Caption:保存本地}
'{ControlTipText: 按零件号保存文件到指定目录}
'{BackColor:}
Option Explicit

Private docs As Object
Private Const mdlname As String = "ASM_3LocalSave"

Sub Localsave()
    Dim origAlert As Boolean: origAlert = CATIA.DisplayFileAlerts
    CATIA.DisplayFileAlerts = False
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then GoTo Cleanup
    
    Dim savePath As String: savePath = KCL.selFdl()
    If savePath = "" Then GoTo Cleanup
    
    On Error GoTo ErrHandler
    Dim rootProd As Product: Set rootProd = CATIA.ActiveDocument.Product
    
    ' 1. 强制将所有子件加载为设计模式，防止 ReferenceProduct 调用失败
    On Error Resume Next
    rootProd.ApplyWorkMode 3   ' 3 = DESIGN_MODE
    On Error GoTo ErrHandler
    
    Set docs = KCL.InitDic(vbTextCompare)
    Dim maxLvl As Integer: maxLvl = 0
    
    Call recurTreeLV(1, rootProd, docs, maxLvl)
    Call SaveByLV(docs, maxLvl, savePath, rootProd)
    MsgBox "批量保存完成！" & vbCrLf & "保存路径：" & savePath, vbInformation, "CATIA批量保存"

Cleanup:
    CATIA.DisplayFileAlerts = origAlert
    Set docs = Nothing
    Set rootProd = Nothing
    Exit Sub

ErrHandler:
    MsgBox "保存失败：" & Err.Description & vbCrLf & "错误代码：" & Err.Number, vbCritical, "CATIA批量保存"
    Resume Cleanup
End Sub

' 递归遍历装配体：按零件号(PartNumber)去重，严格过滤内部虚拟组件 Component
Private Sub recurTreeLV(ByVal lvl As Integer, ByRef aProd As Product, ByRef dict As Object, ByRef maxLvl As Integer)
    If lvl > maxLvl Then maxLvl = lvl
    
    Dim refPrd As Object, refParent As Object
    On Error Resume Next
    Set refPrd = aProd.ReferenceProduct
    If Err.Number <> 0 Or refPrd Is Nothing Then
        Err.Clear
        On Error GoTo 0
        Exit Sub
    End If
    Set refParent = refPrd.Parent
    On Error GoTo 0
    
    Dim isIndependentDoc As Boolean: isIndependentDoc = False
    If TypeName(refParent) = "PartDocument" Then
        isIndependentDoc = True
    ElseIf TypeName(refParent) = "ProductDocument" Then
        If refParent.Product Is refPrd Then isIndependentDoc = True
    End If
    
    If isIndependentDoc Then
        Dim pn As String: pn = Trim$(refPrd.partNumber)
        If pn = "" Then pn = "Unnamed_" & Replace(CreateObject("Scriptlet.TypeLib").GUID, "-", "")
        
        If Not dict.Exists(pn) Then
            dict.Add pn, Array(lvl, aProd)
        Else
            Dim existInfo As Variant: existInfo = dict(pn)
            If lvl > existInfo(0) Then
                existInfo(0) = lvl
                dict(pn) = existInfo
            End If
        End If
    End If
    
    Dim i As Integer
    For i = 1 To aProd.Products.count
        Call recurTreeLV(lvl + 1, aProd.Products.item(i), dict, maxLvl)
    Next i
End Sub

' 按层级从深到浅保存（自底向上，最后显式更新并保存顶层根产品）
Private Sub SaveByLV(ByRef dict As Object, ByVal maxLvl As Integer, ByVal folder As String, ByVal rootProd As Product)
    Dim lvl As Integer, key As Variant, info As Variant
    
    For lvl = maxLvl To 1 Step -1
        For Each key In dict.keys
            info = dict(key) ' info(0)=level, info(1)=product
            If info(0) = lvl Then
                Dim prod As Product: Set prod = info(1)
                Dim targetDoc As Document: Set targetDoc = prod.ReferenceProduct.Parent
                Dim suffix As String: suffix = ""
                
                Select Case TypeName(targetDoc)
                    Case "PartDocument": suffix = ".CATPart"
                    Case "ProductDocument": suffix = ".CATProduct"
                End Select
                
                If suffix <> "" Then
                    Dim fileName As String: fileName = KCL.ReplaceBadChar(CStr(key))
                    Dim fullPath As String: fullPath = folder & "\" & fileName & suffix
                    
                    If StrComp(targetDoc.fullname, fullPath, vbTextCompare) <> 0 Then
                        targetDoc.SaveAs fullPath
                    Else
                        targetDoc.Save
                    End If
                End If
                dict.Remove key
            End If
        Next key
    Next lvl
    
    ' 显式更新并保存顶层根产品文档（确保内部 Component 及其子件链接 100% 落盘）
    Dim rootDoc As Document: Set rootDoc = rootProd.ReferenceProduct.Parent
    Dim rootSuffix As String: rootSuffix = IIf(TypeName(rootDoc) = "PartDocument", ".CATPart", ".CATProduct")
    Dim rootName As String: rootName = KCL.ReplaceBadChar(Trim$(rootProd.ReferenceProduct.partNumber))
    If rootName = "" Then rootName = "RootProduct"
    Dim rootFullPath As String: rootFullPath = folder & "\" & rootName & rootSuffix
    
    On Error Resume Next
    rootProd.Update
    On Error GoTo 0
    
    If StrComp(rootDoc.fullname, rootFullPath, vbTextCompare) <> 0 Then
        rootDoc.SaveAs rootFullPath
    Else
        rootDoc.Save
    End If
End Sub

