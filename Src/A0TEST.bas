Attribute VB_Name = "A0TEST"
'Attribute VB_Name = "CLPDM_Start"
Option Explicit

' ============================================================
'  CLPDM C# 插件启动宏
'  用法：在 CATIA 中 工具→宏→导入本模块，运行 CLPDM_ShowPanel
'  前提：已用 install.bat 注册 Clpdm.Addin.dll（管理员 regasm /codebase）
' ============================================================

Private m_pdm As Object

Private Function Pdm() As Object
    If m_pdm Is Nothing Then
        Set m_pdm = CreateObject("Clpdm.Addin.PdmCommands")
        ' 把 CATIA.Application 直接传给 .NET（比 GetActiveObject 更可靠；旧 DLL 无此方法时忽略错误）
        On Error Resume Next
        m_pdm.SetCatiaApplication CATIA.Application
        If Err.Number <> 0 Then
            MsgBox "SetCatiaApplication 失败: " & Err.Description & " (code " & Err.Number & ")", vbExclamation, "CLPDM"
            Err.Clear
        End If
        On Error GoTo 0
    End If
    Set Pdm = m_pdm
End Function

Public Sub CLPDM_ShowPanel()
    On Error GoTo eh
    Pdm.ShowPanel
    Exit Sub
eh:
    MsgBox "无法启动 CLPDM 面板：" & Err.Description & vbCrLf & _
           "请确认已运行 install.bat 注册 Clpdm.Addin.dll。", vbExclamation
End Sub

Public Sub CLPDM_CheckOut()
    MsgBox Pdm.CheckOut, , "CLPDM 签出"
End Sub

Public Sub CLPDM_CheckIn()
    MsgBox Pdm.CheckIn, , "CLPDM 签入"
End Sub

Public Sub CLPDM_LoadFromVault()
    MsgBox Pdm.LoadFromVault, , "CLPDM 从仓同步"
End Sub

Public Sub CLPDM_NewPart()
    ' 发放一个其他类件号（非紧固件）
    MsgBox Pdm.NewPart(False, ""), , "CLPDM 新件发号"
End Sub

Public Sub CLPDM_Configure()
    Pdm.Configure
End Sub


