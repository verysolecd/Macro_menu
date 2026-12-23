Attribute VB_Name = "CAT_Filepath"

'{GP:7}
'{Ep:findme}
'{Caption:当前文件夹}
'{ControlTipText:打开当前文档或选中子件所在的文件夹}
'{BackColor:}

Option Explicit

Private Const mdlname As String = "CAT_Filepath"

Sub findme()
    If Not KCL.CanExecute("ProductDocument,DrawingDocument,PartDocument") Then Exit Sub
    On Error GoTo ErrHandler

    Dim oDoc As Object: Set oDoc = CATIA.ActiveDocument
    Dim targetDoc As Object: Set targetDoc = oDoc

    ' 若为装配体且结构树上选中了某个子组件，优先定位该子组件对应的文档
    If LCase$(TypeName(oDoc)) = "productdocument" Then
        Dim sel As Object: Set sel = oDoc.Selection
        If sel.count > 0 Then
            On Error Resume Next
            Dim leafPrd As Object: Set leafPrd = sel.item(1).LeafProduct
            If Not leafPrd Is Nothing Then
                Dim refDoc As Object: Set refDoc = leafPrd.ReferenceProduct.Parent
                If Not refDoc Is Nothing Then Set targetDoc = refDoc
            End If
            Err.Clear
            On Error GoTo ErrHandler
        End If
    End If

    If targetDoc.path = "" Then
        MsgBox "目标文档尚未保存至本地磁盘，请先保存后再执行此操作。", vbInformation, "提示"
        Exit Sub
    End If

    KCL.SmartOPenPath targetDoc.FullName
    Exit Sub

ErrHandler:
    MsgBox "打开文件夹失败：" & Err.Description, vbExclamation, "错误"
End Sub

