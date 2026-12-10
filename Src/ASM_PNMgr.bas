Attribute VB_Name = "ASM_PNMgr"
'{GP:3}
'{Ep:PNMgr}
'{Caption:件号与实例名管理}
'{ControlTipText:批量修改零件号或实例名}
'{BackColor:}
'  %Title 零件号 / 实例名批量管理
'  %UI Label    lbl_tip1   目标字符串 (前后缀 / 新字符 / 待删字符):
'  %UI TextBox  txt_str
'  %UI Label    lbl_tip2   被替换的旧字符串 (仅替换时填写):
'  %UI TextBox  txt_oldstr
'  %UI CheckBox chk_isInst 勾选改实例名 (默认改零件号) [False]
'  %UI Button   btn_prefix 添加前缀
'  %UI Button   btn_suffix 添加后缀 (_RevX_)
'  %UI Button   btn_rep    替换字符串
'  %UI Button   btn_del    删除指定字符串
'  %UI Button   btn_delCN  删除所有中文

Option Explicit

Private mWD As Cls_DynaWD
Private Const mdlname As String = "ASM_PNMgr"

' --- 入口函数 ---
Sub PNMgr()
    If Not KCL.CanExecute("ProductDocument,partdocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    Set mWD = New Cls_DynaWD
    mWD.ShowToolbar mdlname
End Sub

' --- 按钮事件绑定区 (对应 %UI Button 名称 + _click) ---
Sub btn_prefix_click()
    ExecuteBatch "PREFIX"
End Sub

Sub btn_suffix_click()
    ExecuteBatch "SUFFIX"
End Sub

Sub btn_rep_click()
    ExecuteBatch "REPLACE"
End Sub

Sub btn_del_click()
    ExecuteBatch "DELETE"
End Sub

Sub btn_delCN_click()
    ExecuteBatch "DEL_CN"
End Sub

' --- 核心调度引擎 ---
Private Sub ExecuteBatch(ByVal opMode As String)
    If mWD Is Nothing Then Exit Sub
    If Not KCL.CanExecute("ProductDocument,partdocument") Then Exit Sub

    ' 1. 读取界面输入与开关状态
    Dim newStr As String: newStr = GetCtrlText("txt_str")
    Dim oldStr As String: oldStr = GetCtrlText("txt_oldstr")
    Dim isInstMode As Boolean: isInstMode = GetCtrlBool("chk_isInst")

    ' 2. 参数前置校验
    If opMode <> "DEL_CN" And newStr = "" Then
        MsgBox "请在【目标字符串】框中输入有效内容！", vbExclamation, "输入提示"
        Exit Sub
    End If
    If opMode = "REPLACE" And oldStr = "" Then
        MsgBox "执行替换操作时，请在【被替换的旧字符串】框中输入要查找的内容！", vbExclamation, "输入提示"
        Exit Sub
    End If

    ' 3. 获取操作根节点（优先取当前树上选中节点，未选则回退默认节点或提示选择）
    Dim targetPrd As Object: Set targetPrd = GetTargetProduct()
    If targetPrd Is Nothing Then Exit Sub

    ' 4. 格式化后缀并执行递归遍历
    If opMode = "SUFFIX" Then newStr = "_Rev" & newStr & "_"

    Dim visitedPN As Object: Set visitedPN = KCL.InitDic()
    Dim modCount As Long: modCount = 0

    TraverseAndModify targetPrd, opMode, isInstMode, oldStr, newStr, visitedPN, modCount

    Set visitedPN = Nothing
    Dim targetLabel As String: targetLabel = IIf(isInstMode, "实例名", "零件号")
    MsgBox targetLabel & "批量修改完成！共更新 " & modCount & " 个节点。", vbInformation, "执行完成"
End Sub

' --- 单一递归遍历与修改器 ---
Private Sub TraverseAndModify(ByVal oprd As Object, _
                              ByVal opMode As String, _
                              ByVal isInstMode As Boolean, _
                              ByVal oldStr As String, _
                              ByVal newStr As String, _
                              ByRef visitedPN As Object, _
                              ByRef modCount As Long)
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
        nextVal = TransformString(curVal, opMode, oldStr, newStr)

        If nextVal <> "" And nextVal <> curVal Then
            On Error Resume Next
            If isInstMode Then
                oprd.Name = nextVal
            Else
                oprd.ReferenceProduct.partNumber = nextVal
                visitedPN(nextVal) = 1
            End If
            If Err.Number = 0 Then modCount = modCount + 1
            Err.Clear
            On Error GoTo 0
        End If
    End If

    Dim childPrd As Object
    If oprd.Products.count > 0 Then
        For Each childPrd In oprd.Products
            TraverseAndModify childPrd, opMode, isInstMode, oldStr, newStr, visitedPN, modCount
        Next
    End If
End Sub

' --- 纯字符串变换逻辑 ---
Private Function TransformString(ByVal src As String, _
                                 ByVal opMode As String, _
                                 ByVal oldStr As String, _
                                 ByVal newStr As String) As String
    Dim baseStr As String
    Select Case opMode
        Case "PREFIX"
            baseStr = KCL.StrAF(src, "_._")
            TransformString = newStr & "_._" & baseStr
        Case "SUFFIX"
            baseStr = KCL.StrBF(src, "_._")
            TransformString = baseStr & "_._" & newStr
        Case "REPLACE"
            TransformString = Replace(src, oldStr, newStr)
        Case "DELETE"
            TransformString = Replace(src, newStr, "")
        Case "DEL_CN"
            TransformString = KCL.rmchn(src)
        Case Else
            TransformString = src
    End Select
End Function

' --- 辅助函数：读取控件与获取节点 ---
Private Function GetTargetProduct() As Object
    Set GetTargetProduct = Nothing
    Dim sel As Selection: Set sel = CATIA.ActiveDocument.Selection
    If sel.count > 0 Then
        On Error Resume Next
        Set GetTargetProduct = sel.item(1).LeafProduct
        Err.Clear
        On Error GoTo 0
    End If
    If GetTargetProduct Is Nothing Then
        If Not PDM Is Nothing Then
            If Not PDM.CurrentProduct Is Nothing Then
                Set GetTargetProduct = PDM.CurrentProduct
                Exit Function
            End If
        End If
        Set GetTargetProduct = KCL.selPrd("请选择要批量修改的起始产品/装配体")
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


