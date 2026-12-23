Attribute VB_Name = "CAT_OPenReadOnly"
'{GP:7}
'{Ep:OpenReadOnlyMgr}
'{Caption:只读安全锁}
'{ControlTipText:批量冻结或解锁当前会话及选中装配树的只读状态，查看状态并仅保存可写文件}
'{BackColor:}

'%Title 装配体只读安全锁
' %UI Button btn_lockAll    1.冻结全部
' %UI Button btn_unlockAll  2.解锁全部
' %UI Button btn_unlockSel  3.解锁选择(及子产品)
' %UI Button btn_lockSel    4.冻结选择(及子产品)
' %UI Button btn_status     5.查看只读状态
' %UI Button btn_saveRW     6.仅保存可写文件

Option Explicit

Private mWD As Cls_DynaWD
Private Const mdlname As String = "CAT_OPenReadOnly"

' === 主入口：启动悬浮工具栏 ===
Public Sub OpenReadOnlyMgr()
    Set mWD = New Cls_DynaWD
    mWD.ShowToolbar mdlname
End Sub

' === 1. 冻结全部 ===
Public Sub btn_lockAll_click()
    SetAllDocsReadOnly True
End Sub

' === 2. 解锁全部 ===
Public Sub btn_unlockAll_click()
    SetAllDocsReadOnly False
End Sub

' === 3. 解锁选择（及子产品） ===
Public Sub btn_unlockSel_click()
    SetSelectionTreeReadOnly False
End Sub

' === 4. 冻结选择（及子产品） ===
Public Sub btn_lockSel_click()
    SetSelectionTreeReadOnly True
End Sub

' === 5. 查看只读状态 ===
Public Sub btn_status_click()
    If CATIA.Documents.count = 0 Then
        MsgBox "当前没有打开的文档。", vbExclamation, "提示"
        Exit Sub
    End If

    Dim docs As Object: Set docs = CATIA.Documents
    Dim i As Long, doc As Object, p As String
    Dim rwList As String: rwList = ""
    Dim roList As String: roList = ""
    Dim newList As String: newList = ""
    Dim rwCnt As Long: rwCnt = 0
    Dim roCnt As Long: roCnt = 0
    Dim newCnt As Long: newCnt = 0

    For i = 1 To docs.count
        Set doc = docs.item(i)
        p = GetDocFullPath(doc)
        If p = "" Or Not KCL.isExists(p) Then
            newCnt = newCnt + 1
            newList = newList & "  [新建未保存] " & doc.Name & vbCrLf
        Else
            On Error Resume Next
            Dim isRO As Boolean: isRO = ((GetAttr(p) And vbReadOnly) <> 0)
            If Err.Number <> 0 Then
                Err.Clear
                roCnt = roCnt + 1
                roList = roList & "  [无法读取属性] " & doc.Name & vbCrLf
            ElseIf isRO Then
                roCnt = roCnt + 1
                roList = roList & "  [只读冻结] " & doc.Name & vbCrLf
            Else
                rwCnt = rwCnt + 1
                rwList = rwList & "  [可写解锁] " & doc.Name & vbCrLf & "             " & p & vbCrLf
            End If
            On Error GoTo 0
        End If
    Next i

    Dim report As String
    report = "当前会话文档总数：" & docs.count & " 个" & vbCrLf & _
             "可写解锁：" & rwCnt & " 个 | 只读冻结：" & roCnt & " 个 | 新建未保存：" & newCnt & " 个" & vbCrLf & _
             String(45, "-") & vbCrLf

    If rwCnt > 0 Then report = report & "【可写解锁清单】" & vbCrLf & rwList & vbCrLf
    If newCnt > 0 Then report = report & "【新建未保存清单】" & vbCrLf & newList & vbCrLf
    If roCnt > 0 Then report = report & "【只读冻结清单】" & vbCrLf & roList

    KCL.new_spWD().Alert report, "当前文档只读状态总览"
End Sub

' === 6. 仅保存可写文件 ===
Public Sub btn_saveRW_click()
    If CATIA.Documents.count = 0 Then
        MsgBox "当前没有打开的文档。", vbExclamation, "提示"
        Exit Sub
    End If
    On Error GoTo ErrHandler

    Dim docs As Object: Set docs = CATIA.Documents
    Dim i As Long, doc As Object, p As String
    Dim savedList As String: savedList = ""
    Dim errList As String: errList = ""
    Dim saveCnt As Long: saveCnt = 0

    KCL.CatiaFreeze True

    ' 倒序遍历优先保存底层子零件，再保存上层装配体
    For i = docs.count To 1 Step -1
        Set doc = docs.item(i)
        p = GetDocFullPath(doc)
        If p <> "" And KCL.isExists(p) Then
            If (GetAttr(p) And vbReadOnly) = 0 Then
                On Error Resume Next
                doc.SaveAs p
                If Err.Number = 0 Then
                    saveCnt = saveCnt + 1
                    savedList = savedList & "  [成功] " & doc.Name & vbCrLf
                Else
                    errList = errList & "  [失败] " & doc.Name & " (" & Err.Description & ")" & vbCrLf
                    Err.Clear
                End If
                On Error GoTo ErrHandler
            End If
        End If
    Next i

    KCL.CatiaFreeze False

    If saveCnt = 0 And errList = "" Then
        MsgBox "未检测到已解锁的可写文件，未执行任何保存。", vbInformation, "保存结果"
    Else
        Dim report As String
        report = "保存完成！共保存可写文件 " & saveCnt & " 个。" & vbCrLf & savedList
        If errList <> "" Then report = report & vbCrLf & "异常条目：" & vbCrLf & errList
        KCL.new_spWD().Alert report, "可写文件保存报告"
    End If
    Exit Sub

ErrHandler:
    KCL.CatiaFreeze False
    MsgBox "保存过程中发生异常：" & Err.Description, vbCritical, "错误"
End Sub

' --- 核心逻辑 A：全会话文档统一冻结 / 解锁 ---
Private Sub SetAllDocsReadOnly(ByVal makeReadOnly As Boolean)
    If CATIA.Documents.count = 0 Then
        MsgBox "当前没有打开的文档。", vbExclamation, "提示"
        Exit Sub
    End If
    On Error GoTo ErrHandler

    Dim docs As Object: Set docs = CATIA.Documents
    Dim i As Long, doc As Object, p As String
    Dim okCnt As Long: okCnt = 0
    Dim skipCnt As Long: skipCnt = 0

    For i = 1 To docs.count
        Set doc = docs.item(i)
        p = GetDocFullPath(doc)
        If p <> "" And KCL.isExists(p) Then
            If ApplyFileReadOnly(p, makeReadOnly) Then
                okCnt = okCnt + 1
            Else
                skipCnt = skipCnt + 1
            End If
        Else
            skipCnt = skipCnt + 1
        End If
    Next i

    Dim actName As String: actName = IIf(makeReadOnly, "冻结(只读)", "解锁(可写)")
    Dim msg As String
    msg = "全部文档" & actName & "完成！" & vbCrLf & "成功处理：" & okCnt & " 个文件"
    If skipCnt > 0 Then msg = msg & vbCrLf & "未保存或无权限跳过：" & skipCnt & " 个"
    MsgBox msg, vbInformation, "执行完成"
    Exit Sub

ErrHandler:
    MsgBox "批量操作异常：" & Err.Description, vbCritical, "错误"
End Sub

' --- 核心逻辑 B：选中节点及其子级递归冻结 / 解锁 ---
Private Sub SetSelectionTreeReadOnly(ByVal makeReadOnly As Boolean)
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    On Error GoTo ErrHandler

    Dim oDoc As Object: Set oDoc = CATIA.ActiveDocument
    Dim sel As Object: Set sel = oDoc.Selection
    If sel.count = 0 Then
        MsgBox "请先在结构树或 3D 视图中选择目标产品或零件！", vbExclamation, "提示"
        Exit Sub
    End If

    Dim visitedDocs As Object: Set visitedDocs = KCL.InitDic(vbTextCompare)
    Dim visitedPrds As Object: Set visitedPrds = KCL.InitDic(vbTextCompare)
    Dim okCnt As Long: okCnt = 0
    Dim nameList As String: nameList = ""

    Dim i As Long, leafPrd As Object
    For i = 1 To sel.count
        Set leafPrd = Nothing
        On Error Resume Next
        Set leafPrd = sel.item(i).LeafProduct
        Err.Clear
        On Error GoTo ErrHandler

        If Not leafPrd Is Nothing Then
            TraverseProductAndSetAttr leafPrd, makeReadOnly, visitedPrds, visitedDocs, okCnt, nameList
        Else
            ProcessSingleDoc oDoc, makeReadOnly, visitedDocs, okCnt, nameList
        End If
    Next i

    Dim actName As String: actName = IIf(makeReadOnly, "冻结(只读)", "解锁(可写)")
    If okCnt = 0 Then
        MsgBox "未检测到可" & actName & "的已保存本地文件（可能尚未保存至硬盘）。", vbInformation, "提示"
    Else
        Dim report As String
        report = "已成功" & actName & "以下 " & okCnt & " 个文件（含选中节点及子级）：" & vbCrLf & nameList
        KCL.new_spWD().Alert report, actName & "结果清单"
    End If
    Exit Sub

ErrHandler:
    MsgBox "处理选中及子级失败：" & Err.Description, vbCritical, "错误"
End Sub

' --- 递归遍历产品树及所有下级子产品 ---
Private Sub TraverseProductAndSetAttr(ByVal oprd As Object, _
                                      ByVal makeReadOnly As Boolean, _
                                      ByRef visitedPrds As Object, _
                                      ByRef visitedDocs As Object, _
                                      ByRef okCnt As Long, _
                                      ByRef nameList As String)
    ' 解锁时顺便切换设计模式，方便直接编辑特征
    If Not makeReadOnly Then
        On Error Resume Next
        oprd.ApplyWorkMode 2
        Err.Clear
        On Error GoTo 0
    End If

    ' 1. 处理当前节点对应的底层文档
    Dim refPrd As Object, targetDoc As Object
    On Error Resume Next
    Set refPrd = oprd.ReferenceProduct
    Set targetDoc = refPrd.Parent
    Err.Clear
    On Error GoTo 0

    If Not targetDoc Is Nothing Then
        ProcessSingleDoc targetDoc, makeReadOnly, visitedDocs, okCnt, nameList
    End If

    ' 2. 按引用零件号去重，避免同一子装配体的多个实例重复深层遍历
    Dim refKey As String: refKey = ""
    On Error Resume Next
    refKey = refPrd.partNumber
    Err.Clear
    On Error GoTo 0

    If refKey <> "" Then
        If visitedPrds.Exists(refKey) Then Exit Sub
        visitedPrds.Add refKey, True
    End If

    ' 3. 递归遍历所有子产品
    Dim children As Object, i As Long
    On Error Resume Next
    Set children = oprd.Products
    Err.Clear
    On Error GoTo 0

    If Not children Is Nothing Then
        For i = 1 To children.count
            TraverseProductAndSetAttr children.item(i), makeReadOnly, visitedPrds, visitedDocs, okCnt, nameList
        Next i
    End If
End Sub

' --- 单个文档去重与属性修改 ---
Private Sub ProcessSingleDoc(ByVal targetDoc As Object, _
                             ByVal makeReadOnly As Boolean, _
                             ByRef visitedDocs As Object, _
                             ByRef okCnt As Long, _
                             ByRef nameList As String)
    Dim p As String: p = GetDocFullPath(targetDoc)
    If p = "" Or visitedDocs.Exists(p) Then Exit Sub
    visitedDocs.Add p, True

    If KCL.isExists(p) Then
        If ApplyFileReadOnly(p, makeReadOnly) Then
            okCnt = okCnt + 1
            nameList = nameList & "  - " & targetDoc.Name & vbCrLf
        End If
    End If
End Sub

' --- 安全读取文档路径与按位设置只读标记 ---
Private Function GetDocFullPath(ByVal doc As Object) As String
    GetDocFullPath = ""
    On Error Resume Next
    GetDocFullPath = doc.FullName
    Err.Clear
    On Error GoTo 0
End Function

Private Function ApplyFileReadOnly(ByVal filePath As String, ByVal makeReadOnly As Boolean) As Boolean
    ApplyFileReadOnly = False
    On Error Resume Next
    If makeReadOnly Then
        SetAttr filePath, (GetAttr(filePath) Or vbReadOnly)
    Else
        SetAttr filePath, (GetAttr(filePath) And Not vbReadOnly)
    End If
ApplyFileReadOnly = (Err.Number = 0)
Err.Clear
On Error GoTo 0
End Function

