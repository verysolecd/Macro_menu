VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Cls_DynaWD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
''===========================================================================
'' Cls_DynaWD
'' 统一的动态 UI 引擎 —— 控件渲染、事件绑定、结果回收与信息提示
''===========================================================================
''
'' 【1. 模块头部注释配置格式】
''   标题格式: ' %Title <窗体标题>
''   控件格式: ' %UI <ControlType> <ControlName> <Caption> <#HexColor> <[DefaultVal]>
''
''   支持控件类型别名 (ControlType):
''     按钮: Button / btn / cmd
''     标签: Label  / lbl
''     文本: Text   / txt / TextBox / txtbox
''     复选: CheckBox / chk
''--------------------------------
''   可选附加项:
''     #HexColor   : 6位十六进制颜色，如 #FF6600
''     [DefaultVal]: 默认值，如 [True] / [False] 或 [默认文本]
''
'' 【2. 数据加载方式】
''   1) getUIcfgfromModDEC modName
''      读取指定模块首个过程之前的声明/注释区，解析 %Title 与 %UI
''   2) AddUIElement CtrlType, CtrlName, Caption, [HexColor], [DefaultVal]
''      代码中动态追加控件定义
''
'' 【3. 显示模式】
''   1) Show [isModal], [ModuleMap], [MacroMap]
''      - vbModal（默认） : 模态阻塞，关闭后通过 Results / btnClicked / IsCancelled 取值
''      - vbModeless       : 非模态工具栏/面板，可传入自定义 ModuleMap / MacroMap
''   2) ShowToolbar modName, [Map_btn2moddule], [Map_btn2clickHandler]
''      快捷显示纵向非模态工具栏；默认按 按钮名 -> 同名模块、按钮名 + "_click" 绑定回调
''   3) Alert Content, [AlertTitle]
''      弹出可滚动、可一键复制的多行文本提示框（无需提前 AddUIElement）
''
'' 【4. 结果回收（模态模式）】
''   - btnClicked : 被点击按钮的 Name；若未点按钮关闭则为 "UserClosed"
''   - IsCancelled: Boolean，用户取消或关闭窗口时为 True
''   - Results    : Dictionary，包含各控件当前值（如 TextBox / CheckBox）及 "btn_clicked"
''
'' 【5. 常用调用示例】
''   ' --- 示例 A：解析模块 %UI 注释并模态执行 ---
''   Dim oWD As New Cls_DynaWD
''   oWD.getUIcfgfromModDEC "ASM_1ex2stp"
''   oWD.Show vbModal
''   If Not oWD.IsCancelled And oWD.btnClicked = "btnOK" Then
''       Dim doLog As Boolean: doLog = CBool(oWD.Results("chk_log"))
''   End If
''
''   ' --- 示例 B：纯代码构建弹窗 ---
''   Dim oWD2 As New Cls_DynaWD
''   oWD2.Title = "参数输入"
''   oWD2.AddUIElement "CheckBox", "chk_auto", "自动保存", , True
''   oWD2.AddUIElement "TextBox", "txt_name", "名称", , "零件01"
''   oWD2.AddUIElement "Button", "btnOK", "确定"
''   oWD2.AddUIElement "Button", "btncancel", "取消"
''   oWD2.Show vbModal
''
''   ' --- 示例 C：非模态工具栏 ---
''   Dim oBar As New Cls_DynaWD
''   oBar.ShowToolbar "ASM_NomOrder"
''
''   ' --- 示例 D：信息/错误提示框 ---
''   Dim oTip As New Cls_DynaWD
''   oTip.Alert "详细错误日志内容...", "执行提示"

Option Explicit
Private mCtrlDefs As Object       ' ArrayList of Dictionary
Private mTitle As String
Private mWD As Object             ' Frm_DynaWD 窗体实例
Private mEventCol As Collection
Private mResultDict As Object
Private mExecuted As Boolean
Private mIsVertical As Variant    ' Empty=Auto, True/False=Manual
Private mPassBtn As Boolean
Private mIsAlertMode As Boolean
Private mAlertMsg As String
Private mPjtPath As String
' --- 剪贴板相关API (Alert复制功能) ---
Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As Any, ByVal Length As LongPtr)
Private Const GMEM_MOVEABLE = &H2
Private Const CF_TEXT = 1
Private WithEvents mCopyBtn As MSForms.CommandButton
Attribute mCopyBtn.VB_VarHelpID = -1
Private Const TAG_ENTRYPNT = "ep"
Private Const TAG_PJTPATH = "pjt_path"
Private Const TAG_MDLNAME = "mdl_name"
Private Const TAG_PASS_BTN = "springwdBTN"
Private Const mdlname As String = "Cls_DynaWD"
Private Sub Class_Initialize()
    Set mCtrlDefs = P_Initlst()
    Set mEventCol = New Collection
    Set mResultDict = P_InitDic()
    mTitle = "请问如何执行"
    mExecuted = False
    mIsVertical = Empty
    mPassBtn = False
    mIsAlertMode = False
    mAlertMsg = ""
    mPjtPath = ""
    On Error Resume Next
    mPjtPath = P_GetVBAprj()
    On Error GoTo 0
End Sub
Private Sub Class_Terminate()
    On Error Resume Next
    If Not mWD Is Nothing Then Unload mWD
    Set mWD = Nothing
    Set mCtrlDefs = Nothing
    Set mEventCol = Nothing
    Set mResultDict = Nothing
    Set mCopyBtn = Nothing
    mExecuted = False
    mIsAlertMode = False
    Err.Clear
    On Error GoTo 0
End Sub
' ═══════════════════════════════════════════════════════════════
'  Section A: 配置属性
' ═══════════════════════════════════════════════════════════════
Public Property Let Title(ByVal val As String)
    mTitle = val
End Property
Public Property Get Title() As String
    Title = mTitle
End Property
Public Property Let isVertical(ByVal val As Boolean)
    mIsVertical = val
End Property
Public Property Let PassBtnName(ByVal val As Boolean)
    mPassBtn = val
End Property
Public Function GetCtrlbyname(ByVal ctrlName As String) As Object
    If mWD Is Nothing Then Set GetCtrlbyname = Nothing: Exit Function
    On Error Resume Next
    Set GetCtrlbyname = mWD.Controls(ctrlName)
    On Error GoTo 0
End Function
' ═══════════════════════════════════════════════════════════════
'  Section B: 数据加载
' ═══════════════════════════════════════════════════════════════
Public Sub getUIcfgfromModDEC(ByVal modName As String)
    Dim rawCode As String
    rawCode = P_getbf1stproc(modName)
    If rawCode = "" Then Exit Sub
    mTitle = ExtractTitle(rawCode)
    Set mCtrlDefs = parseCtrldef(rawCode)
End Sub
Public Sub AddUIElement(ByVal CtrlType As String, _
                        ByVal ctrlName As String, _
                        Optional ByVal Caption As String = "", _
                        Optional ByVal HexColor As String = "", _
                        Optional ByVal DefaultVal As Variant = Empty)
    Dim def As Object: Set def = P_InitDic()
    def.Add "Type", ResolveCtrlType(CtrlType)
    def.Add "Name", ctrlName
    def.Add "Caption", Caption
    def.Add "Color", HexColor
    def.Add "DefaultVal", DefaultVal
    mCtrlDefs.Add def
End Sub
' ═══════════════════════════════════════════════════════════════
'  Section C: 显示 —— Show / ShowToolbar / Alert
' ═══════════════════════════════════════════════════════════════
Public Sub Show(Optional ByVal isModal As FormShowConstants = vbModal, _
                Optional ByVal ModuleMap As Object = Nothing, _
                Optional ByVal MacroMap As Object = Nothing)
    If mExecuted And isModal = vbModal Then Exit Sub
    If mCtrlDefs.count < 1 And Not mIsAlertMode Then Exit Sub
    If Not mWD Is Nothing Then Unload mWD
    Set mWD = New Frm_DynaWD
    mWD.Tag = ""
    Dim isbtnVert As Boolean
    If IsEmpty(mIsVertical) Then
        isbtnVert = (isModal = vbModeless)
    Else
        isbtnVert = mIsVertical
    End If
    If mIsAlertMode Then
        SetupAlertMode
    Else
        mWD.setFrm mTitle, mCtrlDefs, isbtnVert
        BindEvents mWD, ModuleMap, MacroMap
    End If
    If isModal = vbModal Then mExecuted = True
    mWD.Show isModal
    ' 模态窗关闭后收集结果
    If isModal = vbModal And Not mIsAlertMode Then
        If mResultDict Is Nothing Then Set mResultDict = P_InitDic()
        If mWD.Tag = "" Or mWD.Tag = "UserClosed" Then
            mResultDict("btn_clicked") = "UserClosed"
        Else
            mResultDict("btn_clicked") = mWD.Tag
        End If
        mWD.Hide
        Unload mWD
        Set mWD = Nothing
    End If
End Sub
Public Sub ShowToolbar(ByVal modName As String, _
                       Optional ByVal Map_btn2moddule As Object = Nothing, _
                       Optional ByVal Map_btn2clickHandler As Object = Nothing)
    getUIcfgfromModDEC modName
    Me.isVertical = True
    If Map_btn2moddule Is Nothing Or Map_btn2clickHandler Is Nothing Then
        Dim autoMdl As Object, autoFunc As Object
        BuildDefaultMaps modName, autoMdl, autoFunc
        If Map_btn2moddule Is Nothing Then Set Map_btn2moddule = autoMdl
        If Map_btn2clickHandler Is Nothing Then Set Map_btn2clickHandler = autoFunc
    End If
    Show vbModeless, Map_btn2moddule, Map_btn2clickHandler
End Sub
' 信息提示弹窗（支持长文本滚动与一键复制，无需提前 AddUIElement）
Public Sub Alert(ByVal Content As String, Optional ByVal AlertTitle As String = "信息提示")
    mIsAlertMode = True
    mAlertMsg = Content
    mTitle = AlertTitle
    mExecuted = False
    Show vbModal
    mIsAlertMode = False
End Sub
' ═══════════════════════════════════════════════════════════════
'  Section D: 结果回收
' ═══════════════════════════════════════════════════════════════
Public Property Get Results() As Object
    EnsureExecuted
    Set Results = mResultDict
End Property
Public Property Get btnClicked() As Variant
    EnsureExecuted
    btnClicked = IIf(mResultDict.Exists("btn_clicked"), mResultDict("btn_clicked"), "")
End Property
Public Property Get IsCancelled() As Boolean
    EnsureExecuted
    IsCancelled = Not (mResultDict.Exists("btn_clicked") And mResultDict("btn_clicked") <> "" And mResultDict("btn_clicked") <> "UserClosed")
End Property
' ═══════════════════════════════════════════════════════════════
'  Internal: UI 解析
' ═══════════════════════════════════════════════════════════════
Private Function ExtractTitle(ByVal rawCode As String) As String
    ExtractTitle = "请问如何执行"
    Dim regEx As Object: Set regEx = P_getRegexp()
    With regEx
        .Global = True
        .MultiLine = True
        .Pattern = "^\s*'\s*%Title\s+(.*)$"
    End With
    If Not regEx.test(rawCode) Then Exit Function
    Dim matches As Object: Set matches = regEx.Execute(rawCode)
    Dim match As Object
    For Each match In matches
        ExtractTitle = Trim$(match.SubMatches(0))
    Next
End Function
Private Function parseCtrldef(ByVal rawCode As String) As Object
    Set parseCtrldef = P_Initlst()
    Dim lines As Variant: lines = Split(rawCode, vbLf)
    Dim i As Long, def As Object
    For i = LBound(lines) To UBound(lines)
        Set def = ParseSingleUILine(CStr(lines(i)))
        If Not def Is Nothing Then parseCtrldef.Add def
    Next
End Function
' 支持格式: ' %UI <Type> <Name> [Caption] [#HexColor] [[DefaultVal]]
Private Function ParseSingleUILine(ByVal sLine As String) As Object
    Set ParseSingleUILine = Nothing
    sLine = Trim$(Replace(sLine, vbCr, ""))
    If Left$(sLine, 1) <> "'" Then Exit Function
    If InStr(1, sLine, "%UI", vbTextCompare) < 1 Then Exit Function
    Dim regEx As Object: Set regEx = P_getRegexp()
    With regEx
        .Global = False
        .MultiLine = False
        .Pattern = "^\s*'\s*%UI\s+(\w+)\s+(\w+)(?:\s+(.*?))?(?:\s+(#[0-9a-fA-F]{6}))?(?:\s+\[(.*?)\])?\s*$"
    End With
    If Not regEx.test(sLine) Then Exit Function
    Dim m As Object: Set m = regEx.Execute(sLine)(0)
    Set ParseSingleUILine = P_InitDic()
    With ParseSingleUILine
        .Add "Type", ResolveCtrlType(CStr(m.SubMatches(0)))
        .Add "Name", CStr(m.SubMatches(1))
        .Add "Caption", Trim$(CStr(m.SubMatches(2)))
        .Add "Color", Trim$(CStr(m.SubMatches(3)))
        .Add "DefaultVal", Trim$(CStr(m.SubMatches(4)))
    End With
End Function
Private Function ResolveCtrlType(ByVal alias As String) As String
    Select Case LCase$(alias)
        Case "button", "btn", "cmd":                ResolveCtrlType = "Forms.CommandButton.1"
        Case "label", "lbl":                        ResolveCtrlType = "Forms.Label.1"
        Case "text", "txt", "textbox", "txtbox":    ResolveCtrlType = "Forms.TextBox.1"
        Case "checkbox", "chk":                     ResolveCtrlType = "Forms.CheckBox.1"
        Case Else:                                  ResolveCtrlType = "Forms.Label.1"
    End Select
End Function
' ═══════════════════════════════════════════════════════════════
'  Internal: 事件绑定
' ═══════════════════════════════════════════════════════════════
Private Sub BindEvents(ByVal Frm As Object, ByVal Map_btn2moddule As Object, ByVal Map_btn2clickHandler As Object)
    Dim ctl As Control, btnName As String
    Dim handler As Cls_allBTNEVT, mBTNinfo As Object
    Dim isScript As Boolean
    isScript = (Not Map_btn2moddule Is Nothing) And (Not Map_btn2clickHandler Is Nothing)
    Set mEventCol = New Collection
    For Each ctl In Frm.Controls
        If TypeName(ctl) = "CommandButton" Then
            btnName = ctl.Name
            Set handler = New Cls_allBTNEVT
            If isScript Then
                If Map_btn2moddule.Exists(btnName) And Map_btn2clickHandler.Exists(btnName) Then
                    Set mBTNinfo = P_InitDic()
                    mBTNinfo.Add TAG_PJTPATH, mPjtPath
                    mBTNinfo.Add TAG_MDLNAME, Map_btn2moddule(btnName)
                    mBTNinfo.Add TAG_ENTRYPNT, Map_btn2clickHandler(btnName)
                    If mPassBtn Then mBTNinfo.Add TAG_PASS_BTN, True
                    handler.set_ButtonEvent ctl, mBTNinfo, Frm, True
                End If
            Else
                Set handler.ControlBTN = ctl
                handler.ControlID = btnName
                Set handler.ParentFrm = Frm
                Set handler.ResultDict = mResultDict
            End If
            mEventCol.Add handler
        End If
    Next
End Sub
' ═══════════════════════════════════════════════════════════════
'  Internal: Alert 模式设置（多行滚动 + 复制）
' ═══════════════════════════════════════════════════════════════
Private Sub SetupAlertMode()
    Const ALERT_W As Single = 340
    Const ALERT_H As Single = 190
    Const MARGIN As Single = 8
    Const Btn_H As Single = 24
    With mWD
        .Caption = mTitle
        .StartUpPosition = 2
        .Width = ALERT_W + (.Width - .InsideWidth)
        .Height = ALERT_H + (.Height - .InsideHeight)
        .Tag = ""
    End With
    Dim txtMsg As MSForms.TextBox
    Set txtMsg = mWD.Controls.Add("Forms.TextBox.1", "txt_AlertMsg", True)
    With txtMsg
        .Left = MARGIN
        .Top = MARGIN
        .Width = mWD.InsideWidth - 2 * MARGIN
        .Height = mWD.InsideHeight - Btn_H - 3 * MARGIN
        .MultiLine = True
        .WordWrap = True
        .ScrollBars = fmScrollBarsVertical
        .Locked = True
        .Font.Name = "Microsoft YaHei UI"
        .Font.Size = 9.5
        .text = mAlertMsg
    End With
    Dim btnCopy As MSForms.CommandButton
    Set btnCopy = mWD.Controls.Add("Forms.CommandButton.1", "btn_Copy", True)
    With btnCopy
        .Caption = "复制并关闭"
        .Width = 90
        .Height = Btn_H
        .Left = (mWD.InsideWidth - .Width) / 2
        .Top = mWD.InsideHeight - .Height - MARGIN
        .Font.Name = "Microsoft YaHei UI"
        .Font.Size = 9.5
        .Default = True
        .Cancel = True
    End With
    Set mCopyBtn = btnCopy
End Sub
Private Sub mCopyBtn_Click()
    On Error Resume Next
    Dim ansiBytes() As Byte
    ansiBytes = StrConv(mAlertMsg & vbNullChar, vbFromUnicode)
    Dim byteLen As LongPtr: byteLen = UBound(ansiBytes) - LBound(ansiBytes) + 1
    Dim hGlobal As LongPtr, lpGlobal As LongPtr
    hGlobal = GlobalAlloc(GMEM_MOVEABLE, byteLen)
    If hGlobal <> 0 Then
        lpGlobal = GlobalLock(hGlobal)
        If lpGlobal <> 0 Then
            CopyMemory lpGlobal, ansiBytes(0), byteLen
            GlobalUnlock hGlobal
            If OpenClipboard(0) <> 0 Then
                EmptyClipboard
                If SetClipboardData(CF_TEXT, hGlobal) = 0 Then
                    GlobalFree hGlobal
                End If
                CloseClipboard
            Else
                GlobalFree hGlobal
            End If
        Else
            GlobalFree hGlobal
        End If
    End If
    Unload mWD
End Sub
' ═══════════════════════════════════════════════════════════════
'  Internal: 辅助函数
' ═══════════════════════════════════════════════════════════════
Private Sub EnsureExecuted()
    If Not mExecuted And mCtrlDefs.count > 0 Then Show vbModal
End Sub
Private Sub BuildDefaultMaps(ByVal modName As String, _
                             ByRef Map_btn2moddule As Object, _
                             ByRef Map_btn2clickHandler As Object)
    Set Map_btn2moddule = P_InitDic()
    Set Map_btn2clickHandler = P_InitDic()
    Dim def As Object, btnName As String, i As Long
    For i = 0 To mCtrlDefs.count - 1
        Set def = mCtrlDefs(i)
        If def("Type") = "Forms.CommandButton.1" Then
            btnName = def("Name")
            Map_btn2moddule(btnName) = modName
            Map_btn2clickHandler(btnName) = btnName & "_click"
        End If
    Next
End Sub
Private Function P_Initlst() As Object
    Set P_Initlst = CreateObject("System.Collections.ArrayList")
End Function
Private Function P_InitDic(Optional compareMode As Long = vbBinaryCompare) As Object
    Dim dic As Object: Set dic = CreateObject("Scripting.Dictionary")
    dic.compareMode = compareMode
    Set P_InitDic = dic
End Function
Private Function P_getRegexp() As Object
    Set P_getRegexp = CreateObject("VBScript.RegExp")
End Function
Private Function P_GetApc() As Object
    Set P_GetApc = Nothing
    Dim COMObjectName As String
    #If VBA7 Then
        COMObjectName = "MSAPC.Apc.7.1"
    #ElseIf VBA6 Then
        COMObjectName = "MSAPC.Apc.6.2"
    #Else
        Exit Function
    #End If
    On Error Resume Next
    Set P_GetApc = CreateObject(COMObjectName)
    On Error GoTo 0
End Function
Private Function P_GetVBAprj() As String
    P_GetVBAprj = ""
    Dim oApc As Object: Set oApc = P_GetApc()
    If oApc Is Nothing Then Exit Function
    On Error Resume Next
    P_GetVBAprj = oApc.ExecutingProject.VBProject.fileName
    On Error GoTo 0
End Function
Private Function P_getbf1stproc(ByVal modName As String) As String
    P_getbf1stproc = ""
    Dim oApc As Object: Set oApc = P_GetApc()
    If oApc Is Nothing Then Exit Function
    On Error Resume Next
    Dim comp As Object
    Set comp = oApc.ExecutingProject.VBProject.VBComponents(modName)
    On Error GoTo 0
    If comp Is Nothing Then Exit Function
    Dim codemod As Object: Set codemod = comp.CodeModule
    If codemod Is Nothing Then Exit Function
    Dim i As Long, procName As String, startline As Long, prockind As Long
    For i = 1 To codemod.CountOfLines
        procName = codemod.ProcOfLine(i, prockind)
        If procName <> "" Then
            startline = codemod.ProcBodyLine(procName, prockind)
            Exit For
        End If
    Next
    If startline < 1 Then Exit Function
    P_getbf1stproc = codemod.lines(1, startline)
End Function

