Attribute VB_Name = "ASM_1ex2stp"
'{GP:3}
'{EP:ex2stp_zip}
'{Caption:导出stp}
'{ControlTipText: 一键导出stp并压缩到指定路径或本身目录}
'{BackColor:}
'%Title 现在要导出 STP，请选择配置：
'------控件清单--------------------------------------------------
' %UI CheckBox chk_path   是否导出到当前路径  #E0E0E0 [True]
' %UI CheckBox chk_tm     是否更新时间戳到CATIA零件号？ [False]
' %UI CheckBox chk_log    是否更新本次导出日志？ [False]
' %UI TextBox  txt_log    请输入更新内容信息（不必输入日期）
' %UI Button   btnOK      确定 #D6EAF8
' %UI Button   btncancel  取消
'--------------------------------------------------------------------
Option Explicit

Private ErrorMessage As String
Private zippath As String
Private mWD As Cls_DynaWD
Private Const mdlname As String = "ASM_1ex2stp"

Sub ex2stp_zip()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    On Error GoTo ErrHandler
    ErrorMessage = ""
    Dim oDoc As Object: Set oDoc = CATIA.ActiveDocument
    Dim outputpath As String: outputpath = ""
    
    Set mWD = New Cls_DynaWD
    mWD.getUIcfgfromModDEC mdlname
    mWD.Show
    
    If mWD.btnClicked <> "btnOK" Then GoTo Wexit
    
    ' 1. 路径设置
    If mWD.Results("chk_path") Then
        outputpath = IIf(oDoc.path = "", "", oDoc.path)
    Else
        outputpath = KCL.selFdl()
    End If
    If outputpath = "" Then
        ErrorMessage = "缺少导出路径（新文件请先保存或取消勾选当前路径），操作取消！"
        GoTo ShowMessage
    End If
    
    ' 2. 零件号时间戳处理
    Dim ttp As String: ttp = ""
    Dim pn As String: pn = oDoc.Product.partNumber
    If mWD.Results("chk_tm") Then
        ttp = KCL.timestamp("min")
        pn = KCL.strbflast(pn, "_")
        If KCL.ExistsKey(pn, "_") Then
            oDoc.Product.partNumber = pn & ttp
        Else
            oDoc.Product.partNumber = pn & "_" & ttp
        End If
        pn = oDoc.Product.partNumber
    End If
    
    ' 3. STP 文件名处理（仅勾选时间戳时附加后缀，避免产生多余下划线）
    Dim stpname As String
    If ttp <> "" Then
        stpname = KCL.StrBF(pn, "_") & "_" & ttp
    Else
        stpname = pn
    End If
    
    Dim opath(2) As String
    opath(0) = outputpath
    opath(1) = stpname
    opath(2) = "stp"
    Dim stpfilepath As String: stpfilepath = KCL.JoinPathName(opath)
    
    oDoc.ExportData stpfilepath, "stp"
    If Not KCL.isExists(stpfilepath) Then
        ErrorMessage = "STP 导出失败，未找到文件：" & stpfilepath
        GoTo ShowMessage
    End If
    
    If Not ex2zip(stpfilepath) Then GoTo ShowMessage
    KCL.DeleteMe stpfilepath
    
    ' 4. 生成导出日志
    If mWD.Results("chk_log") Then
        Dim logpath As String: logpath = opath(0) & "\stp_export_log.md"
        Dim loginfo As String
        loginfo = "## " & KCL.timestamp("day") & "  " & stpname & ".stp" & vbCrLf & _
                  "  " & mWD.Results("txt_log")
        KCL.Appendtext KCL.getmd(logpath), loginfo
    End If

ShowMessage:
    If ErrorMessage <> "" Then
        MsgBox ErrorMessage, vbCritical, "导出异常"
    Else
        MsgBox "导出成功！" & vbCrLf & _
               "压缩包路径：" & zippath & vbCrLf & _
               "原始 STP 文件已自动清理。", vbInformation, "完成"
        KCL.SmartOPenPath zippath
    End If

Wexit:
    Set mWD = Nothing
    Set oDoc = Nothing
    ErrorMessage = ""
    Exit Sub

ErrHandler:
    ErrorMessage = "导出过程发生错误：" & Err.Description
    Resume ShowMessage
End Sub

Private Function ex2zip(ByVal oFilepath As String) As Boolean
    On Error GoTo seterror
    ex2zip = False
    Dim result As Long, shell As Object, cmd As String, path7z As String
    path7z = "D:\for use\7-Zip\7z.exe"
    
    If KCL.isExists(path7z) Then
        zippath = oFilepath & ".7z"
        cmd = """" & path7z & """ a -t7z -mx=9 """ & zippath & """ """ & oFilepath & """"
    Else
        zippath = oFilepath & ".zip"
        cmd = "powershell -Command ""Compress-Archive -Path '""" & oFilepath & """' -DestinationPath '""" & zippath & """' -CompressionLevel Optimal -Force"""
    End If
    
    Set shell = CreateObject("WScript.Shell")
    result = shell.Run(cmd, 0, True)
    If KCL.isExists(zippath) Then
        ex2zip = True
        Exit Function
    End If

seterror:
    ErrorMessage = "压缩失败！请确保 PowerShell 版本不低于 5.0 或 7-Zip 已正确安装。"
    ex2zip = False
End Function


