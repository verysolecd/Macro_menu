Attribute VB_Name = "ASM_2Localsend"
'{GP:3}
'{Ep:sendDir}
'{Caption:备份到路径}
'{ControlTipText:send当前根产品到路径}
'{BackColor:}
Option Explicit

Private Const mdlname As String = "ASM_2Localsend"

Sub sendDir()
    If Not KCL.CanExecute("ProductDocument,DrawingDocument,PartDocument") Then Exit Sub
    Dim origAlert As Boolean: origAlert = CATIA.DisplayFileAlerts
    CATIA.DisplayFileAlerts = True
    
    Dim oDoc As Object: Set oDoc = CATIA.ActiveDocument
    ' 1. 必须先校验路径存在，再做后续截取，防止未保存文档报错
    If oDoc.path = "" Or Not KCL.isExists(oDoc.path) Then
        MsgBox "当前文档尚未保存到本地，或路径不存在，无法备份！", vbExclamation, "备份提示"
        CATIA.DisplayFileAlerts = origAlert
        Exit Sub
    End If
    
    Dim ipath_name As String: ipath_name = oDoc.path & "\" & oDoc.Name
    Dim opath As String: opath = KCL.ofParentPath(oDoc.path)
    If Right$(opath, 1) <> "\" Then opath = opath & "\"
    
    Dim pn As String
    If KCL.IsObj_T(oDoc, "DrawingDocument") Then
        pn = KCL.strbflast(oDoc.Name, ".")
    Else
        pn = oDoc.Product.partNumber
    End If
    
    ' 2. 清理中文与多余空格，纯中文零件号时自动回退为 Backup
    Dim fName As String: fName = Trim$(KCL.rmchn(pn))
    If fName = "" Then fName = "Backup"
    Dim bckFolderName As String
    bckFolderName = Trim$(KCL.strbflast(fName, "_")) & "_" & KCL.timestamp("min")
    Dim bckpath As String: bckpath = opath & bckFolderName
    
    ' 3. 确认并执行 SendTo
    Dim imsg As String: imsg = "将备份到：" & vbCrLf & bckpath & vbCrLf & vbCrLf & "您确认吗？"
    If MsgBox(imsg, vbYesNo + vbExclamation, "备份确认") = vbYes Then
        On Error GoTo ErrHandler
        Dim oSend As Object: Set oSend = CATIA.CreateSendTo()
        oSend.KeepDirectory 1   ' 1 = keepdir，0 = no keep dir
        oSend.SetInitialFile ipath_name
        oSend.SetDirectoryFile bckpath
        oSend.Run
        MsgBox "已经备份到：" & vbCrLf & bckpath, vbInformation, "备份完成"
    End If

Cleanup:
    CATIA.DisplayFileAlerts = origAlert
    Set oDoc = Nothing
    Exit Sub

ErrHandler:
    MsgBox "备份失败：" & Err.Description & vbCrLf & "目标路径：" & bckpath, vbCritical, "备份异常"
    Resume Cleanup
End Sub

