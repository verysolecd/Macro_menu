Option Explicit

' --- 布局与间距常量 ---
Private Const Frm_LH_gap As Single = 4       ' 左右边距
Private Const Frm_Top_gap As Single = 4      ' 顶部边距
Private Const RowGap As Single = 3           ' 行与行之间的垂直间距
Private Const ColGap As Single = 4           ' 同行水平控件间距

' --- 控件基准尺寸 ---
Private Const cls_H As Single = 16           ' 单行文本/标签高度
Private Const cls_W As Single = 70           ' 空文本框默认基准宽度
Private Const Max_Txt_W As Single = 160      ' 文本框初始测算最大宽度上限（防超长路径撑出屏幕）
Private Const Btn_H As Single = 20           ' 按钮标准高度
Private Const Btn_Min_W As Single = 68       ' 按钮最小宽度

' --- 底部品牌署名 ---
Private Const lb_H As Single = 15
Private Const itl As String = "键盘造车手出品"

' --- 字体与配色 ---
Private Const cls_frontsize As Single = 9.5
Private Const Frm_color As Long = &H8000000F

Private WithEvents lblAuthor As MSForms.Label
Private Const mdlname As String = "Frm_DynaWD"

' --- 主构建函数（三遍流式网格布局：支持行首 @H / @V + 跨行同列对齐 + ControlTipText） ---
Public Sub setFrm(ByVal ttl As String, ByVal cfgs As Object, Optional ByVal isVert As Boolean = False)
    Dim rows As Object: Set rows = KCL.Initlst()
    Dim curRowCtrls As Object: Set curRowCtrls = KCL.Initlst()
    Dim curRowW As Single: curRowW = 0
    Dim curRowMaxH As Single: curRowMaxH = 0
    Dim contentMaxW As Single: contentMaxW = 90 ' 保证至少完整容纳底部公众号署名

    Dim cfg As Object, ctr As Control
    Dim CtrlType As String, ctrlName As String, ctrlCap As String, layoutDir As String
    Dim reqW As Single, reqH As Single

       ' =========================================================================
    ' 第一遍扫描（Pass 1）：实例化控件、精确测量尺寸并按 @H (接续前项) / @V (另起一行) 分行
    ' =========================================================================
    For Each cfg In cfgs
        CtrlType = CStr(cfg("Type"))
        ctrlName = CStr(cfg("Name"))
        ctrlCap = CStr(cfg("Caption"))
        layoutDir = IIf(cfg.Exists("Layout"), UCase$(CStr(cfg("Layout"))), "V")

        ' 语义修正：如果当前控件标记为 @H，且当前行已有控件，则直接接续在当前行右侧；否则先封存上一行再另起新行
        If layoutDir <> "H" And curRowCtrls.count > 0 Then
            CommitRow rows, curRowCtrls, curRowW, curRowMaxH
        End If

        Set ctr = Me.Controls.Add(CtrlType, ctrlName, True)
        With ctr
            .Font.Size = cls_frontsize
            .WordWrap = False

            If CtrlType <> "Forms.TextBox.1" Then
                .Caption = ctrlCap
            End If

            ' 设置自定义背景色
            If cfg.Exists("Color") And CStr(cfg("Color")) <> "" Then
                On Error Resume Next
                .BackColor = KCL.ParseHex(CStr(cfg("Color")))
                Err.Clear
                On Error GoTo 0
            End If

            ' 应用默认值
            If cfg.Exists("DefaultVal") Then
                ApplyDefaultValue ctr, CtrlType, cfg("DefaultVal")
            End If

            ' 应用鼠标悬停提示 (ControlTipText)
            If cfg.Exists("TipText") And CStr(cfg("TipText")) <> "" Then
                On Error Resume Next
                .ControlTipText = CStr(cfg("TipText"))
                Err.Clear
                On Error GoTo 0
            End If

            ' 精确测算尺寸（修复 CheckBox/OptionButton 长文字截断）
            Select Case CtrlType
                Case "Forms.CommandButton.1"
                    .AutoSize = True
                    reqW = .Width + 16
                    If reqW < Btn_Min_W Then reqW = Btn_Min_W
                    .AutoSize = False
                    reqH = Btn_H
                    BindShortcutKey ctr

'                Case "Forms.TextBox.1"
'                    If .text = "" Then .text = ctrlCap
'                    reqW = MeasureTextWidth(.text, cls_frontsize)
'                    If reqW > Max_Txt_W Then reqW = Max_Txt_W
'                    reqH = cls_H + 2
                Case "Forms.TextBox.1"
                    If .text = "" Then .text = ctrlCap
                    ' 检测是否包含换行符（多行文本模式）
                    If InStr(1, .text, vbLf) > 0 Or InStr(1, .text, vbCr) > 0 Then
                        .MultiLine = True
                        .WordWrap = True
                        .ScrollBars = fmScrollBarsVertical
                        .EnterKeyBehavior = True
                        Dim lineCnt As Long
                        lineCnt = UBound(Split(Replace(.text, vbCrLf, vbLf), vbLf)) + 1
                        If lineCnt > 5 Then lineCnt = 5   ' 最多展示 4 行，超出显示滚动条
                        reqW = 200
                        reqH = lineCnt * 13 + 6
                    Else
                        ' 普通单行文本保持原有紧凑测算逻辑
                        reqW = MeasureTextWidth(.text, cls_frontsize)
                        If reqW > Max_Txt_W Then reqW = Max_Txt_W
                        reqH = cls_H + 2
                    End If


                Case "Forms.Label.1"
                    .AutoSize = True
                    reqW = .Width + 4
                    reqH = cls_H

                Case "Forms.CheckBox.1", "Forms.OptionButton.1"
                    .AutoSize = True
                    ' 保持 AutoSize = True 或在 AutoSize 后额外加宽 10 磅，彻底杜绝括号文字被截断
                    reqW = .Width + 10
                    .AutoSize = False
                    reqH = cls_H

                Case Else
                    .AutoSize = True
                    reqW = .Width + 6
                    reqH = cls_H
            End Select

            .Width = reqW
            .Height = reqH
        End With

        If curRowCtrls.count > 0 Then curRowW = curRowW + ColGap
        curRowW = curRowW + reqW
        If reqH > curRowMaxH Then curRowMaxH = reqH
        curRowCtrls.Add ctr
    Next cfg

    ' 收尾最后一行
    If curRowCtrls.count > 0 Then
        CommitRow rows, curRowCtrls, curRowW, curRowMaxH
    End If


    ' =========================================================================
    ' 第二遍扫描（Pass 2）：统计跨行各列最大宽度（实现多行标签/文本框垂直对齐）
    ' =========================================================================
    Dim colMaxW As Object: Set colMaxW = KCL.InitDic()
    Dim rIdx As Long, rInfo As Object, rCtrls As Object
    Dim cIdx As Long, cItem As Control

    For rIdx = 0 To rows.count - 1
        Set rInfo = rows(rIdx)
        Set rCtrls = rInfo("Ctrls")
        If rCtrls.count > 1 And Not IsAllButtonsRow(rCtrls) Then
            For cIdx = 0 To rCtrls.count - 1
                Set cItem = rCtrls(cIdx)
                If Not colMaxW.Exists(cIdx) Then
                    colMaxW.Add cIdx, cItem.Width
                ElseIf cItem.Width > CSng(colMaxW(cIdx)) Then
                    colMaxW(cIdx) = cItem.Width
                End If
            Next cIdx
        End If
    Next rIdx

    Dim alignedRowW As Single
    For rIdx = 0 To rows.count - 1
        Set rInfo = rows(rIdx)
        Set rCtrls = rInfo("Ctrls")
        If rCtrls.count > 1 And Not IsAllButtonsRow(rCtrls) Then
            alignedRowW = 0
            For cIdx = 0 To rCtrls.count - 1
                If cIdx > 0 Then alignedRowW = alignedRowW + ColGap
                alignedRowW = alignedRowW + CSng(colMaxW(cIdx))
            Next cIdx
            If alignedRowW > contentMaxW Then contentMaxW = alignedRowW
        Else
            If CSng(rInfo("Width")) > contentMaxW Then contentMaxW = CSng(rInfo("Width"))
        End If
    Next rIdx

    ' =========================================================================
    ' 第三遍扫描（Pass 3）：精确定位 X/Y（垂直居中对齐）并拉伸行末控件填满宽度
    ' =========================================================================
    Dim curTop As Single: curTop = Frm_Top_gap
    Dim curLeft As Single, rMaxH As Single, slotW As Single

    For rIdx = 0 To rows.count - 1
        Set rInfo = rows(rIdx)
        Set rCtrls = rInfo("Ctrls")
        rMaxH = CSng(rInfo("MaxH"))
        curLeft = Frm_LH_gap

        If IsAllButtonsRow(rCtrls) And rCtrls.count > 1 Then
            Dim eachBtnW As Single
            eachBtnW = (contentMaxW - (rCtrls.count - 1) * ColGap) / rCtrls.count
            For cIdx = 0 To rCtrls.count - 1
                Set cItem = rCtrls(cIdx)
                cItem.Left = curLeft
                cItem.Top = curTop + (rMaxH - cItem.Height) / 2
                cItem.Width = eachBtnW
                curLeft = curLeft + eachBtnW + ColGap
            Next cIdx
        Else
            For cIdx = 0 To rCtrls.count - 1
                Set cItem = rCtrls(cIdx)
                cItem.Left = curLeft
                cItem.Top = curTop + (rMaxH - cItem.Height) / 2

                If rCtrls.count > 1 And colMaxW.Exists(cIdx) Then
                    slotW = CSng(colMaxW(cIdx))
                Else
                    slotW = cItem.Width
                End If

                If cIdx = rCtrls.count - 1 Then
                    If TypeName(cItem) = "TextBox" Or TypeName(cItem) = "CommandButton" Then
                        cItem.Width = contentMaxW - (curLeft - Frm_LH_gap)
                    End If
                End If

                curLeft = curLeft + slotW + ColGap
            Next cIdx
        End If

        curTop = curTop + rMaxH + RowGap
    Next rIdx

    FinalizeForm ttl, contentMaxW, curTop
End Sub

' --- 辅助：判断该行是否全为按钮 ---
Private Function IsAllButtonsRow(ByVal rCtrls As Object) As Boolean
    Dim i As Long
    For i = 0 To rCtrls.count - 1
        If TypeName(rCtrls(i)) <> "CommandButton" Then
            IsAllButtonsRow = False
            Exit Function
        End If
    Next i
    IsAllButtonsRow = (rCtrls.count > 0)
End Function

' --- 辅助：封存一行控件 ---
Private Sub CommitRow(ByRef rows As Object, _
                      ByRef curRowCtrls As Object, _
                      ByRef curRowW As Single, _
                      ByRef curRowMaxH As Single)
    Dim rDict As Object: Set rDict = KCL.InitDic()
    rDict.Add "Ctrls", curRowCtrls
    rDict.Add "Width", curRowW
    rDict.Add "MaxH", curRowMaxH
    rows.Add rDict

    Set curRowCtrls = KCL.Initlst()
    curRowW = 0
    curRowMaxH = 0
End Sub

' --- 辅助：利用临时标签精确测量 TextBox 文本宽度 ---
Private Function MeasureTextWidth(ByVal txt As String, ByVal fntSize As Single) As Single
    If txt = "" Then
        MeasureTextWidth = cls_W
        Exit Function
    End If
    Dim tmpLbl As MSForms.Label
    Set tmpLbl = Me.Controls.Add("Forms.Label.1", "_tmpMeasureLbl", False)
    With tmpLbl
        .Font.Size = fntSize
        .WordWrap = False
        .AutoSize = True
        .Caption = txt
        MeasureTextWidth = .Width + 12
    End With
    Me.Controls.Remove "_tmpMeasureLbl"
End Function

' --- 应用控件默认值 ---
Private Sub ApplyDefaultValue(ByVal ctr As Control, ByVal CtrlType As String, ByVal defVal As Variant)
    If IsEmpty(defVal) Or CStr(defVal) = "" Then Exit Sub
    On Error Resume Next
    Select Case CtrlType
        Case "Forms.CheckBox.1", "Forms.OptionButton.1"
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
' --- 窗体最终尺寸定型与底部署名 ---
Private Sub FinalizeForm(ByVal ttl As String, ByVal contentMaxW As Single, ByVal curTop As Single)
    Dim finalInsideW As Single: finalInsideW = contentMaxW + 2 * Frm_LH_gap
    Dim authorTop As Single: authorTop = curTop + 2
    Set lblAuthor = Me.Controls.Add("Forms.Label.1", "lblAuthor", True)
    With lblAuthor
        .Caption = itl
        .Top = authorTop
        .Height = lb_H
        .Left = Frm_LH_gap
        .Width = contentMaxW
        .Font.Size = cls_frontsize - 1.2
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
        .Font.Size = cls_frontsize
        .StartUpPosition = 2
        .Width = finalInsideW + (.Width - .InsideWidth)
        .Height = finalInsideH + (.Height - .InsideHeight)
    End With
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
