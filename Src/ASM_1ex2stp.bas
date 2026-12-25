'
'{GP:3}
'{EP:ex2stp_zip}
'{Caption:导出stp}
'{ControlTipText: 一键导出stp并压缩到指定路径或本身目录}
'{BackColor:}
'%Title 导出 STP 配置
' %UI @H CheckBox chk_path   导出到当前目录 [True]
' %UI @V CheckBox chk_tm     更新零件号(._时间戳) [False]
' %UI @V CheckBox chk_log    记录日志: [False]
' %UI @V TextBox  txt_log
' %UI @V Button   btncancel  取消
' %UI @H Button   btnOK      执行导出

Option Explicit

Private ErrorMessage As String
Private zippath As String
Private Const mdlname As String = "ASM_1ex2stp"
Private Const SEP_SUFFIX As String = "._"   ' 与 ASM_PNMgr 保持一致的右侧后缀锚点

Sub ex2stp_zip()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    On Error GoTo ErrHandler
    ErrorMessage = ""

    Dim oDoc As Object: Set oDoc = CATIA.ActiveDocument
    Dim res As Object: Set res = KCL.new_spWD(mdlname).Results
    If res("btn_clicked") <> "btnOK" Then GoTo Wexit

  ' 1. 路径设置（改用 If...Else 避免 IIf 强制触发 selFdl 弹窗）
    Dim outputpath As String
    If res("chk_path") Then
        outputpath = oDoc.path
    Else
        outputpath = KCL.selFdl()
    End If
    If outputpath = "" Then
        ErrorMessage = "缺少导出路径（新文件请先保存或取消勾选当前路径），操作取消！"
        GoTo ShowMessage
    End If

    ' 2. 零件号时间戳处理（采用 ._ 专属锚点，无损更新后缀）
    Dim ttp As String: ttp = ""
    Dim pn As String: pn = oDoc.Product.partNumber
    If res("chk_tm") Then
        ttp = KCL.timestamp("min")
        pn = UpdateSuffixAnchor(pn, ttp)
        oDoc.Product.partNumber = pn
    End If

'    ' 3. STP 导出与压缩（文件名直接与当前零件号一致）
'    Dim stpname As String: stpname = pn
'    Dim stpfilepath As String: stpfilepath = KCL.GetFso.BuildPath(outputpath, stpname & ".stp")
'
'
    ' 3. STP 导出与压缩（使用 KCL.ReplaceSpcChar 清洗零件号中的非法文件名字符）
    Dim stpname As String: stpname = KCL.ReplaceSpcChar(pn)
    Dim stpfilepath As String: stpfilepath = KCL.GetFso.BuildPath(outputpath, stpname & ".stp")

    oDoc.ExportData stpfilepath, "stp"
    If Not KCL.isExists(stpfilepath) Then
        ErrorMessage = "STP 导出失败，未找到文件：" & stpfilepath
        GoTo ShowMessage
    End If

    If Not ex2zip(stpfilepath) Then GoTo ShowMessage
    KCL.DeleteMe stpfilepath

    ' 4. 生成导出日志
    If res("chk_log") Then
        Dim logTxt As String: logTxt = Trim$(CStr(res("txt_log")))
        If logTxt = "" Then logTxt = "常规版本导出"
        Dim logpath As String: logpath = KCL.GetFso.BuildPath(outputpath, "stp_export_log.md")
        Dim loginfo As String
        loginfo = "## " & KCL.timestamp("day") & "  " & stpname & ".stp" & vbCrLf & _
                  "  " & logTxt
        KCL.Appendtext KCL.getmd(logpath), loginfo
    End If

ShowMessage:
    If ErrorMessage <> "" Then
        KCL.new_spWD().Alert ErrorMessage, "导出异常"
    Else
        MsgBox "导出成功！" & vbCrLf & _
               "压缩包路径：" & zippath & vbCrLf & _
               "原始 STP 文件已自动清理。", vbInformation, "完成"
        KCL.SmartOPenPath zippath
    End If

Wexit:
    Set res = Nothing
    Set oDoc = Nothing
    ErrorMessage = ""
    Exit Sub

ErrHandler:
    ErrorMessage = "导出过程发生错误：" & Err.Description
    Resume ShowMessage
End Sub

' --- 右侧后缀专属锚点 (._) 更新器：兼容 ASM_PNMgr，绝不截断原件号 ---
Private Function UpdateSuffixAnchor(ByVal src As String, ByVal newSuffix As String) As String
    Dim pos As Long: pos = InStrRev(src, SEP_SUFFIX, -1, vbBinaryCompare)
    If pos > 1 And (pos + Len(SEP_SUFFIX) - 1) < Len(src) Then
        UpdateSuffixAnchor = Left$(src, pos - 1) & SEP_SUFFIX & newSuffix
    Else
        UpdateSuffixAnchor = src & SEP_SUFFIX & newSuffix
    End If
End Function

Private Function ex2zip(ByVal oFilepath As String) As Boolean
    On Error GoTo seterror
    ex2zip = False
    Dim shell As Object, cmd As String, path7z As String
    path7z = "D:\for use\7-Zip\7z.exe"

    If KCL.isExists(path7z) Then
        zippath = oFilepath & ".7z"
        cmd = """" & path7z & """ a -t7z -mx=9 """ & zippath & """ """ & oFilepath & """"
    Else
        zippath = oFilepath & ".zip"
        Dim safeSrc As String: safeSrc = Replace(oFilepath, "'", "''")
        Dim safeDst As String: safeDst = Replace(zippath, "'", "''")
        cmd = "powershell -NoProfile -Command ""Compress-Archive -LiteralPath '" & safeSrc & "' -DestinationPath '" & safeDst & "' -CompressionLevel Optimal -Force"""
    End If

    Set shell = CreateObject("WScript.Shell")
    shell.Run cmd, 0, True
    If KCL.isExists(zippath) Then
        ex2zip = True
        Exit Function
    End If

seterror:
    ErrorMessage = "压缩失败！请确保 PowerShell 版本不低于 5.0 或 7-Zip 已正确安装。"
    ex2zip = False
End Function
