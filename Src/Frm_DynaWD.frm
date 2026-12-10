VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Frm_DynaWD 
   Caption         =   "UserForm1"
   ClientHeight    =   915
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   1800
   OleObjectBlob   =   "Frm_DynaWD.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Frm_DynaWD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'
'' --- 布局与间距常量 ---
'Private Const Frm_LH_gap As Single = 2       ' 左右边距
'Private Const Frm_Top_gap As Single = 2      ' 顶部留白（避免紧贴标题栏）
'Private Const ItmGap As Single = 2           ' 控件垂直间距
'Private Const BtnGap As Single = 3           ' 横排按钮水平间距
'
'' --- 控件默认尺寸 ---
'Private Const cls_H As Single = 16         ' 单行控件基准高度
'Private Const cls_W As Single = cls_H * 10     ' 默认控件宽度
'
'Private Const Btn_H As Single = cls_H * 1.8        ' 按钮默认高度
'Private Const Btn_W As Single = Btn_H * 1 / 0.618       ' 按钮默认宽度
'' --- 字体与配色 ---
'Private Const cls_FONT_NAME As String = "Tahoma"
'Private Const cls_frontsize As Single = 9.5
'Private Const Frm_color As Long = &H8000000F
''Private Const BTN_color As Long = &H8000000F ' 按钮灰蓝
'Private Const mdlname As String = "Frm_DynaWD"
'
'' --- 主构建函数 ---
'Public Sub setFrm(ByVal ttl As String, ByVal cfgs As Object, Optional ByVal isVert As Boolean = False)
'    Dim Btnlst As Object: Set Btnlst = KCL.Initlst
'    Dim stretchCtrls As Object: Set stretchCtrls = KCL.Initlst
'    Dim cfg As Object, ctr As Control
'    Dim curTop As Single: curTop = Frm_Top_gap
'    Dim btnLeft As Single: btnLeft = Frm_LH_gap
'    Dim CtrlType As String, ctrlName As String, ctrlCap As String
'
'    For Each cfg In cfgs
'        CtrlType = CStr(cfg("Type"))
'        ctrlName = CStr(cfg("Name"))
'        ctrlCap = CStr(cfg("Caption"))
'
'        Set ctr = Me.Controls.Add(CtrlType, ctrlName, True)
'        With ctr
'            .Font.Name = cls_FONT_NAME
'            .Font.Size = cls_frontsize
'            .AutoSize = False
'            .Height = cls_H
'            .Width = cls_W
'
'            If CtrlType <> "Forms.TextBox.1" Then
'                .Caption = ctrlCap
'            End If
'
'            ' 设置自定义背景色
'            If cfg.Exists("Color") Then
'                If CStr(cfg("Color")) <> "" Then
'                    On Error Resume Next
'                    .BackColor = KCL.ParseHex(CStr(cfg("Color")))
'                    Err.Clear
'                    On Error GoTo 0
'                End If
'            End If
'
'            ' 设置默认值（支持 CheckBox / TextBox）
'            If cfg.Exists("DefaultVal") Then
'                ApplyDefaultValue ctr, CtrlType, cfg("DefaultVal")
'            End If
'
'            ' --- 布局逻辑 ---
'            If isVert Then
'                ' === 竖排模式（工具栏/纵向表单） ===
'                .Left = Frm_LH_gap
'                .Top = curTop
'                Select Case CtrlType
'                    Case "Forms.CommandButton.1"
'                        .Width = IIf(Btn_W < 96, 96, Btn_W)
'                        .Height = Btn_H
'                    Case "Forms.TextBox.1"
'                        .text = ctrlCap
'                        .Height = cls_H + 4
'                        stretchCtrls.Add ctr
'                    Case "Forms.Label.1"
'                        .AutoSize = True
'                        stretchCtrls.Add ctr
'                    Case Else
'                        .AutoSize = True
'                        stretchCtrls.Add ctr
'                End Select
'                curTop = curTop + .Height + ItmGap
'            Else
'                ' === 横排模式（标准对话框，底部按钮横向排列） ===
'                If CtrlType = "Forms.CommandButton.1" Then
'                    Btnlst.Add ctr
'                Else
'                    .Left = Frm_LH_gap
'                    .Top = curTop
'                    Select Case CtrlType
'                        Case "Forms.TextBox.1"
'                            .Height = cls_H * 1.6
'                            .Width = cls_W * 1.25
'                            .text = ctrlCap
'                            stretchCtrls.Add ctr
'                        Case "Forms.Label.1", "Forms.CheckBox.1"
'                            .AutoSize = True
'                            .Height = cls_H
'                            stretchCtrls.Add ctr
'                    End Select
'                    curTop = curTop + .Height + ItmGap
'                End If
'            End If
'        End With
'    Next
'
'    ' --- 横排模式底部按钮行布局 ---
'    If Not isVert And Btnlst.count > 0 Then
'        curTop = curTop + 2
'        Dim btn As Control
'        For Each btn In Btnlst
'            With btn
'                .Top = curTop
'                .Height = Btn_H
'                .Left = btnLeft
'                .Width = Btn_W
'                ' 自动绑定默认回车/ESC快捷键
'                BindShortcutKey btn
'            End With
'            btnLeft = btnLeft + btn.Width + BtnGap
'        Next
'        curTop = curTop + Btn_H + ItmGap
'    End If
'
'    FinalizeForm ttl, stretchCtrls, isVert
'End Sub
'
'' --- 应用控件默认值 ---
'Private Sub ApplyDefaultValue(ByVal ctr As Control, ByVal CtrlType As String, ByVal defVal As Variant)
'    If IsEmpty(defVal) Or CStr(defVal) = "" Then Exit Sub
'    On Error Resume Next
'    Select Case CtrlType
'        Case "Forms.CheckBox.1"
'            ctr.Value = CBool(defVal)
'        Case "Forms.TextBox.1"
'            ctr.text = CStr(defVal)
'    End Select
'    Err.Clear
'    On Error GoTo 0
'End Sub
'
'' --- 自动识别确定/取消按钮绑定回车与ESC ---
'Private Sub BindShortcutKey(ByVal btn As Control)
'    Dim nm As String: nm = LCase$(btn.Name)
'    On Error Resume Next
'    If nm = "btnok" Or nm = "btn_ok" Or nm = "btn_run" Or nm = "btn_yes" Then
'        btn.Default = True
'    ElseIf InStr(1, nm, "cancel") > 0 Or InStr(1, nm, "exit") > 0 Or nm = "btn_no" Then
'        btn.Cancel = True
'    End If
'    Err.Clear
'    On Error GoTo 0
'End Sub
'
'' --- 窗体最终尺寸定型与自适应拉伸 ---
'Private Sub FinalizeForm(ByVal ttl As String, ByVal stretchCtrls As Object, ByVal isVert As Boolean)
'    Dim maxW As Single, maxH As Single, ctr As Control
'    For Each ctr In Me.Controls
'        If ctr.Visible Then
'            If ctr.Left + ctr.Width > maxW Then maxW = ctr.Left + ctr.Width
'            If ctr.Top + ctr.Height > maxH Then maxH = ctr.Top + ctr.Height
'        End If
'    Next
'
'    ' 保证横排弹窗有合理的最小宽度
'    If Not isVert And maxW < 210 Then maxW = 210
'
'    With Me
'        .Caption = ttl
'        .BackColor = Frm_color
'        .Font.Name = cls_FONT_NAME
'        .Font.Size = cls_frontsize
'        .StartUpPosition = 2
'        .Width = maxW + (.Width - .InsideWidth) + Frm_LH_gap
'        .Height = maxH + (.Height - .InsideHeight) + Frm_Top_gap
'    End With
'
'    ' 统一拉伸文本框与标签宽度，保持左右边距严格对称
'    Dim t As Control
'    For Each t In stretchCtrls
'        If TypeName(t) = "TextBox" Then
'            t.Width = Me.InsideWidth - 2 * Frm_LH_gap
'        ElseIf isVert And TypeName(t) = "CommandButton" Then
'            t.Width = Me.InsideWidth - 2 * Frm_LH_gap
'        End If
'    Next
'End Sub
'
'Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
'    If CloseMode = vbFormControlMenu Then
'        Me.Tag = "UserClosed"
'        Cancel = 1
'        Me.Hide
'    End If
'End Sub
'
'Private Sub UserForm_Click()
'    toMP
'End Sub
'
'Private Sub lbL_jpzcs_Click()
'    toMP
'End Sub
'
Option Explicit
' --- 布局与间距常量（与主菜单 Frm_Menu 保持视觉统一） ---
Private Const Frm_LH_gap As Single = 3       ' 左右边距
Private Const Frm_Top_gap As Single = 3      ' 顶部边距
Private Const ItmGap As Single = 1.5         ' 控件垂直间距
Private Const BtnGap As Single = 2           ' 横排按钮水平间距
' --- 控件基准尺寸 ---
Private Const cls_H As Single = 16           ' 单行控件基准高度
Private Const cls_W As Single = 120          ' 默认控件基准宽度
Private Const Btn_H As Single = 20           ' 按钮高度（与主程序完全一致）
Private Const Btn_W As Single = 56           ' 横排按钮默认宽度
' --- 底部品牌署名 ---
Private Const lb_H As Single = 13
Private Const itl As String = "公众号:键盘造车手"
' --- 字体与配色 ---
Private Const cls_FONT_NAME As String = "Tahoma"
Private Const cls_frontsize As Single = 9.5
Private Const Frm_color As Long = &H8000000F
Private Const mdlname As String = "Frm_DynaWD"
Private WithEvents lblAuthor As MSForms.Label
Attribute lblAuthor.VB_VarHelpID = -1
' --- 主构建函数 ---
Public Sub setFrm(ByVal ttl As String, ByVal cfgs As Object, Optional ByVal isVert As Boolean = False)
    Dim Btnlst As Object: Set Btnlst = KCL.Initlst
    Dim stretchCtrls As Object: Set stretchCtrls = KCL.Initlst
    Dim cfg As Object, ctr As Control
    Dim curTop As Single: curTop = Frm_Top_gap
    Dim btnLeft As Single: btnLeft = Frm_LH_gap
    Dim CtrlType As String, ctrlName As String, ctrlCap As String
    Dim contentMaxW As Single: contentMaxW = 110 ' 保证至少能完整容纳底部公众号署名
    For Each cfg In cfgs
        CtrlType = CStr(cfg("Type"))
        ctrlName = CStr(cfg("Name"))
        ctrlCap = CStr(cfg("Caption"))
        Set ctr = Me.Controls.Add(CtrlType, ctrlName, True)
        With ctr
            .Font.Name = cls_FONT_NAME
            .Font.Size = cls_frontsize
            .AutoSize = False
            .Height = cls_H
            .Width = cls_W
            If CtrlType <> "Forms.TextBox.1" Then
                .Caption = ctrlCap
            End If
            ' 设置自定义背景色
            If cfg.Exists("Color") Then
                If CStr(cfg("Color")) <> "" Then
                    On Error Resume Next
                    .BackColor = KCL.ParseHex(CStr(cfg("Color")))
                    Err.Clear
                    On Error GoTo 0
                End If
            End If
            ' 设置默认值（支持 CheckBox / TextBox）
            If cfg.Exists("DefaultVal") Then
                ApplyDefaultValue ctr, CtrlType, cfg("DefaultVal")
            End If
            ' --- 布局逻辑 ---
            If isVert Then
                ' === 竖排模式（工具栏/纵向表单） ===
                .Left = Frm_LH_gap
                .Top = curTop
                Select Case CtrlType
                    Case "Forms.CommandButton.1"
                        .AutoSize = True
                        If .Width + 16 > contentMaxW Then contentMaxW = .Width + 16
                        .AutoSize = False
                        .Height = Btn_H
                        stretchCtrls.Add ctr
                    Case "Forms.TextBox.1"
                        .text = ctrlCap
                        .Height = cls_H + 2
                        stretchCtrls.Add ctr
                    Case "Forms.Label.1"
                        .AutoSize = True
                        If .Width > contentMaxW Then contentMaxW = .Width
                    Case "Forms.CheckBox.1"
                        .AutoSize = True
                        If .Width + 4 > contentMaxW Then contentMaxW = .Width + 4
                    Case Else
                        .AutoSize = True
                        If .Width > contentMaxW Then contentMaxW = .Width
                End Select
                curTop = curTop + .Height + ItmGap
            Else
                ' === 横排模式（标准对话框，底部按钮横向排列） ===
                If CtrlType = "Forms.CommandButton.1" Then
                    Btnlst.Add ctr
                Else
                    .Left = Frm_LH_gap
                    .Top = curTop
                    Select Case CtrlType
                        Case "Forms.TextBox.1"
                            .Height = cls_H + 2
                            .Width = cls_W
                            .text = ctrlCap
                            stretchCtrls.Add ctr
                        Case "Forms.Label.1", "Forms.CheckBox.1"
                            .AutoSize = True
                            .Height = cls_H
                            If .Width + 4 > contentMaxW Then contentMaxW = .Width + 4
                    End Select
                    curTop = curTop + .Height + ItmGap
                End If
            End If
        End With
    Next
    ' --- 横排模式底部按钮行布局 ---
    If Not isVert And Btnlst.count > 0 Then
        curTop = curTop + 2
        Dim btn As Control
        For Each btn In Btnlst
            With btn
                .Top = curTop
                .Height = Btn_H
                .Left = btnLeft
                .Width = Btn_W
                BindShortcutKey btn
            End With
            btnLeft = btnLeft + btn.Width + BtnGap
        Next
        If (btnLeft - BtnGap - Frm_LH_gap) > contentMaxW Then
            contentMaxW = btnLeft - BtnGap - Frm_LH_gap
        End If
        curTop = curTop + Btn_H + ItmGap
    End If
    FinalizeForm ttl, stretchCtrls, isVert, contentMaxW, curTop
End Sub
' --- 应用控件默认值 ---
Private Sub ApplyDefaultValue(ByVal ctr As Control, ByVal CtrlType As String, ByVal defVal As Variant)
    If IsEmpty(defVal) Or CStr(defVal) = "" Then Exit Sub
    On Error Resume Next
    Select Case CtrlType
        Case "Forms.CheckBox.1"
            ctr.Value = CBool(defVal)
        Case "Forms.TextBox.1"
            ctr.text = CStr(defVal)
    End Select
    Err.Clear
    On Error GoTo 0
End Sub
' --- 自动识别确定/取消按钮绑定回车与ESC ---
Private Sub BindShortcutKey(ByVal btn As Control)
    Dim nm As String: nm = LCase$(btn.Name)
    On Error Resume Next
    If nm = "btnok" Or nm = "btn_ok" Or nm = "btn_run" Or nm = "btn_yes" Then
        btn.Default = True
    ElseIf InStr(1, nm, "cancel") > 0 Or InStr(1, nm, "exit") > 0 Or nm = "btn_no" Then
        btn.Cancel = True
    End If
    Err.Clear
    On Error GoTo 0
End Sub
' --- 窗体最终尺寸定型、自适应拉伸与底部署名 ---
Private Sub FinalizeForm(ByVal ttl As String, _
                         ByVal stretchCtrls As Object, _
                         ByVal isVert As Boolean, _
                         ByVal contentMaxW As Single, _
                         ByVal curTop As Single)
    Dim finalInsideW As Single: finalInsideW = contentMaxW + 2 * Frm_LH_gap
    ' 添加底部公众号署名（与主菜单 Frm_Menu 样式一致）
    Dim authorTop As Single: authorTop = curTop + 2
    Set lblAuthor = Me.Controls.Add("Forms.Label.1", "lblAuthor", True)
    With lblAuthor
        .Caption = itl
        .Top = authorTop
        .Height = lb_H
        .Left = Frm_LH_gap
        .Width = contentMaxW
        .Font.Name = cls_FONT_NAME
        .Font.Size = cls_frontsize
        .Font.Underline = True
        .ForeColor = vbBlue
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
        .TextAlign = fmTextAlignCenter
        .WordWrap = False
        .AutoSize = False
    End With
    Dim finalInsideH As Single: finalInsideH = authorTop + lb_H + Frm_Top_gap
    With Me
        .Caption = ttl
        .BackColor = Frm_color
        .Font.Name = cls_FONT_NAME
        .Font.Size = cls_frontsize
        .StartUpPosition = 2
        .Width = finalInsideW + (.Width - .InsideWidth)
        .Height = finalInsideH + (.Height - .InsideHeight)
    End With
    ' 统一拉伸文本框与竖排按钮宽度，保持左右边距严格对称
    Dim t As Control
    For Each t In stretchCtrls
        t.Width = contentMaxW
    Next
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Me.Tag = "UserClosed"
        Cancel = 1
        Me.Hide
    End If
End Sub
Private Sub UserForm_Click()
    toMP
End Sub
Private Sub lblAuthor_Click()
    toMP
End Sub

