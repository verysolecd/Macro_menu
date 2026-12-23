Attribute VB_Name = "ASM_PNMgr"
'{GP:3}
'{Ep:PNMgr}
'{Caption:件号实例管理}
'{ControlTipText:批量修改结构树零件号、实例名及实例序号重排}
'{BackColor:}
'  %Title 件号与实例名批量管理

'  %UI @V Option   opt_prefix   更新 _. 前缀 [False]
'  %UI @H Option   opt_suffix   更新 ._ 后缀 [True]
'  %UI @V Label    lbl_new      前后缀/新字符/实例名: #FFFF00
'  %UI @H TextBox  txt_new
'  %UI @V Option   opt_replace  替换指定字符 [False]
'  %UI @H Option   opt_delete   删除指定字符 [False]
'  %UI @V Label    lbl_old      替换/删除的旧字符: #FFFF00
'  %UI @H TextBox  txt_old
'  %UI @V label lbl_batchpn   批处理:
'  %UI @H Button   btn_pn      零件号
'  %UI @H Button   btn_inst    实例名
'  %UI @V label lbl_sortinst   实例排序:
'  %UI @H Button   btn_sortLV    当前层
'  %UI @H Button   btn_sortFull  全局

Option Explicit

Private mWD As Cls_DynaWD
Private Const mdlname As String = "ASM_PNMgr"
Private Const SEP_PREFIX As String = "_."   ' 左侧前缀专属锚点，如 PRJ1_.8101_FRONT
Private Const SEP_SUFFIX As String = "._"   ' 右侧后缀专属锚点，如 8101_FRONT._RevA

' --- 入口函数 ---
Sub PNMgr()
    If Not KCL.CanExecute("ProductDocument,partdocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    Set mWD = New Cls_DynaWD
    mWD.ShowToolbar mdlname
End Sub

' --- 批量改名双按钮回调 ---
Sub btn_pn_click()
    ExecuteModify False
End Sub

Sub btn_inst_click()
    ExecuteModify True
End Sub

' --- 实例名排序双按钮回调 (整合自 ASM_NomOrder) ---
Sub btn_sortLV_click()
    ExecuteSort False
End Sub

Sub btn_sortFull_click()
    ExecuteSort True
End Sub

' --- 核心调度 1：批量修改零件号 / 实例名 ---
Private Sub ExecuteModify(ByVal isInstMode As Boolean)
    If mWD Is Nothing Then Exit Sub
    If Not KCL.CanExecute("ProductDocument,partdocument") Then Exit Sub

    ' 1. 识别当前互斥选中的操作模式（完全隔离未选中模式的文本框残留）
    Dim opMode As String
    If GetCtrlBool("opt_prefix") Then
        opMode = "PREFIX"
    ElseIf GetCtrlBool("opt_suffix") Then
        opMode = "SUFFIX"
    ElseIf GetCtrlBool("opt_replace") Then
        opMode = "REPLACE"
    ElseIf GetCtrlBool("opt_delete") Then
        opMode = "DELETE"
    Else
        MsgBox "请先选择一种操作模式（前缀 / 后缀 / 替换 / 删除）！", vbExclamation, "提示"
        Exit Sub
    End If

    Dim newStr As String: newStr = GetCtrlText("txt_new")
    Dim oldStr As String: oldStr = GetCtrlText("txt_old")

    ' 2. 按当前选定模式做独立参数校验与格式化
    Select Case opMode
        Case "PREFIX"
            If newStr = "" Then
                MsgBox "请在【前后缀/新字符/新实例名】框中输入前缀内容！", vbExclamation, "提示"
                Exit Sub
            End If
            If Right$(newStr, Len(SEP_PREFIX)) = SEP_PREFIX Then
                newStr = Left$(newStr, Len(newStr) - Len(SEP_PREFIX))
            End If
            While Len(newStr) > 0 And (Right$(newStr, 1) = "_" Or Right$(newStr, 1) = ".")
                newStr = Left$(newStr, Len(newStr) - 1)
            Wend
            If newStr = "" Then
                MsgBox "前缀内容不能为空或仅包含分隔符！", vbExclamation, "提示"
                Exit Sub
            End If
            newStr = newStr & SEP_PREFIX

        Case "SUFFIX"
            If newStr = "" Then
                MsgBox "请在【前后缀/新字符/新实例名】框中输入后缀内容！", vbExclamation, "提示"
                Exit Sub
            End If
            If Left$(newStr, Len(SEP_SUFFIX)) = SEP_SUFFIX Then
                newStr = Mid$(newStr, Len(SEP_SUFFIX) + 1)
            End If
            While Len(newStr) > 0 And (Left$(newStr, 1) = "_" Or Left$(newStr, 1) = ".")
                newStr = Mid$(newStr, 2)
            Wend
            If newStr = "" Then
                MsgBox "后缀内容不能为空或仅包含分隔符！", vbExclamation, "提示"
                Exit Sub
            End If
            newStr = SEP_SUFFIX & newStr

        Case "REPLACE"
            If oldStr = "" Then
                MsgBox "请在【替换/删除的旧字符】框中输入要查找的旧字符！", vbExclamation, "提示"
                Exit Sub
            End If
            If newStr = "" Then
                MsgBox "请在【前后缀/新字符/新实例名】框中输入新字符！若要删除字符，请选择【删除指定字符】模式。", vbExclamation, "提示"
                Exit Sub
            End If
            If oldStr = newStr Then
                MsgBox "新字符与旧字符完全相同，无需修改。", vbInformation, "提示"
                Exit Sub
            End If

        Case "DELETE"
            If oldStr = "" Then
                MsgBox "请在【替换/删除的旧字符】框中输入要删除的字符！", vbExclamation, "提示"
                Exit Sub
            End If
    End Select

    ' 3. 获取操作起始节点（优先取树上当前选中节点，未选则提示点选）
    Dim rootNode As Object: Set rootNode = GetTargetNode("请在结构树中选择要修改的产品或零件")
    If rootNode Is Nothing Then Exit Sub

    ' 4. 冻结屏幕刷新并执行安全遍历
    Dim visitedPN As Object: Set visitedPN = KCL.InitDic()
    Dim modCount As Long: modCount = 0
    Dim skipCount As Long: skipCount = 0

    KCL.CatiaFreeze True
    On Error GoTo ErrHandler

    TraverseTree rootNode, opMode, isInstMode, oldStr, newStr, visitedPN, modCount, skipCount

    KCL.CatiaFreeze False
    Set visitedPN = Nothing

    Dim modeName As String: modeName = IIf(isInstMode, "实例名", "零件号")
    Dim msg As String
    msg = modeName & "修改完成！" & vbCrLf & "成功更新：" & modCount & " 个节点"
    If skipCount > 0 Then
        msg = msg & vbCrLf & "无需更改/跳过：" & skipCount & " 个节点"
    End If
    MsgBox msg, vbInformation, "执行完成"
    Exit Sub

ErrHandler:
    KCL.CatiaFreeze False
    MsgBox "执行过程中发生异常：" & Err.Description, vbCritical, "错误"
End Sub

' --- 核心调度 2：实例名序号重排 ---
Private Sub ExecuteSort(ByVal isFullTree As Boolean)
    If mWD Is Nothing Then Exit Sub
    If Not KCL.CanExecute("ProductDocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM

    Dim selPrd As Object: Set selPrd = GetTargetNode("请选择要重命名排序的产品")
    If selPrd Is Nothing Then Exit Sub

    ' 复用 txt_new 作为新实例名基准（留空则保持原实例名规律）
    Dim baseInstName As String: baseInstName = GetCtrlText("txt_new")
    Dim targetPN As String: targetPN = selPrd.ReferenceProduct.partNumber
    Dim sortCount As Long: sortCount = 0

    KCL.CatiaFreeze True
    On Error GoTo SortErrHandler

    If isFullTree Then
        Dim mrootPrd As Object: Set mrootPrd = CATIA.ActiveDocument.Product
        sortCount = PDM.RenameInstByPN_Tree(mrootPrd, targetPN, baseInstName, "00")
    Else
        sortCount = PDM.RenameInstByPN_Level(selPrd, baseInstName, "00")
    End If

    KCL.CatiaFreeze False

    If sortCount = 0 Then
        MsgBox "未找到零件号 [" & targetPN & "] 的可重命名实例，未执行重命名。", vbInformation, "提示"
    Else
        MsgBox "重命名排序完成！零件号 [" & targetPN & "]，共处理 " & sortCount & " 个实例。", vbInformation, "完成"
    End If
    Exit Sub

SortErrHandler:
    KCL.CatiaFreeze False
    MsgBox "实例排序过程中发生异常：" & Err.Description, vbCritical, "错误"
End Sub

' --- 递归遍历与安全写入 ---
Private Sub TraverseTree(ByVal oprd As Object, _
                       ByVal opMode As String, _
                       ByVal isInstMode As Boolean, _
                       ByVal oldStr As String, _
                       ByVal newStr As String, _
                       ByRef visitedPN As Object, _
                       ByRef modCount As Long, _
                       ByRef skipCount As Long)
    Dim curVal As String, nextVal As String
    Dim needProcess As Boolean: needProcess = True

    If isInstMode Then
        curVal = oprd.Name
    Else
        curVal = oprd.ReferenceProduct.partNumber
        If visitedPN.Exists(curVal) Then needProcess = False
    End If

    If needProcess Then
        If Not isInstMode Then visitedPN(curVal) = 1
        nextVal = SafeTransform(curVal, opMode, oldStr, newStr)

        If nextVal <> "" And nextVal <> curVal Then
            On Error Resume Next
            If isInstMode Then
                oprd.Name = nextVal
            Else
                oprd.ReferenceProduct.partNumber = nextVal
                visitedPN(nextVal) = 1
            End If

            If Err.Number = 0 Then
                modCount = modCount + 1
            Else
                skipCount = skipCount + 1
                Err.Clear
            End If
            On Error GoTo 0
        Else
            skipCount = skipCount + 1
        End If
    End If

    Dim childPrd As Object
    If oprd.Products.count > 0 Then
        For Each childPrd In oprd.Products
            TraverseTree childPrd, opMode, isInstMode, oldStr, newStr, visitedPN, modCount, skipCount
        Next
    End If
End Sub

' --- 字符串安全变换（双向锚点隔离 + 独立替换/删除保护） ---
Private Function SafeTransform(ByVal src As String, _
                               ByVal opMode As String, _
                               ByVal oldStr As String, _
                               ByVal newStr As String) As String
    SafeTransform = src
    Dim pos As Long, coreBody As String
    Dim replaced As String

    Select Case opMode
        Case "PREFIX"
            pos = InStr(1, src, SEP_PREFIX, vbBinaryCompare)
            If pos > 1 And (pos + Len(SEP_PREFIX) - 1) < Len(src) Then
                coreBody = Mid$(src, pos + Len(SEP_PREFIX))
                SafeTransform = newStr & coreBody
            Else
                SafeTransform = newStr & src
            End If

        Case "SUFFIX"
            pos = InStrRev(src, SEP_SUFFIX, -1, vbBinaryCompare)
            If pos > 1 And (pos + Len(SEP_SUFFIX) - 1) < Len(src) Then
                coreBody = Left$(src, pos - 1)
                SafeTransform = coreBody & newStr
            Else
                SafeTransform = src & newStr
            End If

        Case "REPLACE"
            If InStr(1, src, oldStr, vbBinaryCompare) > 0 Then
                replaced = Replace(src, oldStr, newStr, 1, -1, vbBinaryCompare)
                If Trim$(replaced) <> "" Then
                    SafeTransform = replaced
                End If
            End If

        Case "DELETE"
            If InStr(1, src, oldStr, vbBinaryCompare) > 0 Then
                replaced = Replace(src, oldStr, "", 1, -1, vbBinaryCompare)
                If Trim$(replaced) <> "" Then
                    SafeTransform = replaced
                End If
            End If
    End Select
End Function

' --- 辅助函数 ---
Private Function GetTargetNode(ByVal promptMsg As String) As Object
    Set GetTargetNode = Nothing
    Dim sel As Selection: Set sel = CATIA.ActiveDocument.Selection
    If sel.count > 0 Then
        On Error Resume Next
        Set GetTargetNode = sel.item(1).LeafProduct
        Err.Clear
        On Error GoTo 0
    End If
    If GetTargetNode Is Nothing Then
        Set GetTargetNode = KCL.selPrd(promptMsg)
    End If
End Function

Private Function GetCtrlText(ByVal ctrlName As String) As String
    GetCtrlText = ""
    Dim ctl As Object: Set ctl = mWD.GetCtrlbyname(ctrlName)
    If Not ctl Is Nothing Then GetCtrlText = Trim$(CStr(ctl.text))
End Function

Private Function GetCtrlBool(ByVal ctrlName As String) As Boolean
    GetCtrlBool = False
    Dim ctl As Object: Set ctl = mWD.GetCtrlbyname(ctrlName)
    If Not ctl Is Nothing Then GetCtrlBool = CBool(ctl.Value)
End Function


