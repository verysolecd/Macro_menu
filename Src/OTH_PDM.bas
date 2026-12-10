Attribute VB_Name = "OTH_PDM"
' ============================================
' 模块功能: 本地轻量级 PDM 签入/签出 + 重量审计 (V1.0 原型)
'
' [依赖]
'   - OTH_OPenRR.bas : LockAllFiles_Internal 等基础只读能力
'   - Cls_PDM.cls    : getBomLine 提取 Mass/Material/Thickness
'   - config\vault.ini : Vault 路径与用户配置
'
' [V1.0 存储约定]
'   - 锁标记 : <MasterDir>\<文件名>.lock  (内容: "用户|时间")
'   - 审计表 : <CsvLogFile>  (PDM_History_Log.csv, 12 列)
'   - 归档   : <HistoryDir>\<件号>_<版本>_<时间戳>.CATPart
'
' [包含宏命令]
'   1. CheckOut_Selection : [签出] 检查锁->写占位->解除本地只读
'   2. CheckIn_Unlocked   : [签入] 算重->ΔMass->备注->归档->覆盖主库->写审计->释放锁
'   3. PDM_SelfTest       : [自检] 不依赖文档, 验证配置/锁/CSV/版本逻辑
'   4. ViewWeightHistory  : [报表] 按件号导出重量历史到 Excel (带一键筛选)
' ============================================
Option Explicit

#If VBA7 Then
    Private Declare PtrSafe Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" ( _
        ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpDefault As String, _
        ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
#Else
    Private Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" ( _
        ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpDefault As String, _
        ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
#End If

Private Const DEFAULT_INI As String = "g:\CLPDM\config\vault.ini"
Private Const CSV_HEADER As String = "log_id,part_number,revision,author,commit_time,prev_mass_kg,new_mass_kg,delta_mass_g,material,thickness_mm,change_note,backup_file_path"
Private Const mdlname As String = "OTH_PDM"
Private mTestCsv As String   ' self-test CSV redirect (empty = use real config)

'============================================
' 配置读取
'============================================
Private Function PdmIniPath() As String
    Dim p As String
    p = Environ("CLPDM_INI")
    If p <> "" And dir(p) <> "" Then
        PdmIniPath = p
        Exit Function
    End If
    PdmIniPath = DEFAULT_INI
End Function

Private Function IniRead(ByVal sec As String, ByVal key As String, ByVal def As String) As String
    Dim buf As String * 512
    Dim n As Long
    n = GetPrivateProfileString(sec, key, def, buf, 511, PdmIniPath())
    IniRead = Left$(buf, n)
End Function

Private Function CurrentUser() As String
    Dim u As String, c As String
    u = Environ("USERNAME"): If u = "" Then u = "User"
    c = Environ("COMPUTERNAME"): If c = "" Then c = "PC"
    CurrentUser = u & "-" & c
End Function

' 主库路径: 按文件名映射到 MasterDir
Private Function VaultMasterPath(ByVal docFileName As String) As String
    Dim mDir As String
    mDir = IniRead("Vault", "MasterDir", "")
    If Right$(mDir, 1) = "\" Then mDir = Left$(mDir, Len(mDir) - 1)
    VaultMasterPath = mDir & "\" & docFileName
End Function

Private Function HistoryDir() As String
    HistoryDir = IniRead("Vault", "HistoryDir", "")
End Function

Private Function CsvPath() As String
    If mTestCsv <> "" Then
        CsvPath = mTestCsv
        Exit Function
    End If
    CsvPath = IniRead("Vault", "CsvLogFile", "")
End Function

Private Sub EnsureFolder(ByVal folderPath As String)
    If folderPath = "" Then Exit Sub
    If dir(folderPath, vbDirectory) = "" Then MkDir folderPath
End Sub

'============================================
' 锁标记文件
'============================================
Private Function LockPath(ByVal masterPath As String) As String
    LockPath = masterPath & ".lock"
End Function

' 返回 "用户|时间"; 不存在返回 ""
Private Function ReadLock(ByVal lockFile As String) As String
    If dir(lockFile) = "" Then
        ReadLock = ""
        Exit Function
    End If
    Dim f As Integer, s As String
    f = FreeFile
    On Error Resume Next
    Open lockFile For Input As #f
    Line Input #f, s
    Close #f
    On Error GoTo 0
    ReadLock = s
End Function

Private Sub WriteLock(ByVal lockFile As String, ByVal user As String)
    Dim f As Integer
    f = FreeFile
    Open lockFile For Output As #f
    Print #f, user & "|" & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Close #f
End Sub

Private Sub ReleaseLock(ByVal lockFile As String)
    On Error Resume Next
    If dir(lockFile) <> "" Then Kill lockFile
    On Error GoTo 0
End Sub

'============================================
' CSV 审计日志
'============================================
Private Function CsvEscape(ByVal s As String) As String
    CsvEscape = """" & Replace(s, """", """""") & """"
End Function

' 解析一行 CSV -> 数组 (支持带引号字段)
Private Function ParseCsvLine(ByVal line As String) As Variant
    Dim fields() As String
    Dim cnt As Long: cnt = 0
    ReDim fields(0 To 15)
    Dim i As Long, inQ As Boolean, cur As String
    Dim ch As String
    For i = 1 To Len(line)
        ch = Mid$(line, i, 1)
        If ch = """" Then
            If inQ And Mid$(line, i + 1, 1) = """" Then
                cur = cur & """"
                i = i + 1
            Else
                inQ = Not inQ
            End If
        ElseIf ch = "," And Not inQ Then
            fields(cnt) = cur: cnt = cnt + 1
            ReDim Preserve fields(0 To cnt + 10)
            cur = ""
        Else
            cur = cur & ch
        End If
    Next i
    fields(cnt) = cur
    ReDim Preserve fields(0 To cnt)
    ParseCsvLine = fields
End Function

' 扫描 CSV, 返回该件号最后一条记录的 版本号/质量/日志行数
Private Sub ReadLastRecord(ByVal pn As String, ByRef outRev As String, ByRef outMass As Double, ByRef outLines As Long)
    outRev = "": outMass = -1: outLines = 0
    Dim p As String: p = CsvPath()
    If p = "" Or dir(p) = "" Then Exit Sub
    Dim f As Integer, line As String, arr As Variant
    f = FreeFile
    On Error Resume Next
    Open p For Input As #f
    If Err.Number <> 0 Then
        Close #f
        On Error GoTo 0
        Exit Sub
    End If
    Dim first As Boolean: first = True
    Do While Not EOF(f)
        Line Input #f, line
        If line = "" Then GoTo NextLine
        If first Then
            first = False
            GoTo NextLine
        End If
        outLines = outLines + 1
        arr = ParseCsvLine(line)
        If UBound(arr) >= 6 Then
            If arr(1) = pn Then
                outRev = arr(2)
                outMass = val(arr(6))
            End If
        End If
NextLine:
    Loop
    Close #f
    On Error GoTo 0
End Sub

Private Function NextRevFor(ByVal pn As String) As String
    Dim rev As String, mass As Double, lines As Long
    ReadLastRecord pn, rev, mass, lines
    If rev = "" Then NextRevFor = "A.01": Exit Function
    Dim dot As Long: dot = InStr(rev, ".")
    If dot = 0 Then NextRevFor = rev & ".02": Exit Function
    Dim mj As String, mn As Long
    mj = Left$(rev, dot - 1)
    mn = val(Mid$(rev, dot + 1)) + 1
    NextRevFor = mj & "." & Format$(mn, "00")
End Function

' 追加一条审计记录
Private Sub AppendHistory(ByVal pn As String, ByVal rev As String, ByVal author As String, _
                          ByVal prevMass As Double, ByVal newMass As Double, ByVal deltaG As Double, _
                          ByVal material As String, ByVal thickness As Double, _
                          ByVal note As String, ByVal backupPath As String)
    Dim p As String: p = CsvPath()
    If p = "" Then Exit Sub
    EnsureFolder Left$(p, InStrRev(p, "\") - 1)
    Dim rev2 As String, mass2 As Double, lines As Long
    ReadLastRecord pn, rev2, mass2, lines
    Dim f As Integer
    f = FreeFile
    Dim isNew As Boolean: isNew = (dir(p) = "")
    Open p For Append As #f
    If isNew Then Print #f, CSV_HEADER
    Print #f, (lines + 1) & "," & CsvEscape(pn) & "," & CsvEscape(rev) & "," & CsvEscape(author) & "," & _
              CsvEscape(Format$(Now, "yyyy-mm-dd hh:nn:ss")) & "," & _
              IIf(prevMass < 0, "", CStr(prevMass)) & "," & CStr(newMass) & "," & CStr(deltaG) & "," & _
              CsvEscape(material) & "," & CStr(thickness) & "," & CsvEscape(note) & "," & CsvEscape(backupPath)
    Close #f
End Sub

' 归档当前主库文件到 History
Private Function ArchiveToHistory(ByVal masterPath As String, ByVal pn As String, ByVal rev As String) As String
    ArchiveToHistory = ""
    If dir(masterPath) = "" Then Exit Function
    Dim hDir As String: hDir = HistoryDir()
    If hDir = "" Then Exit Function
    EnsureFolder hDir
    Dim newName As String
    newName = hDir & "\" & pn & "_" & rev & "_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & dir(masterPath)
    FileCopy masterPath, newName
    ArchiveToHistory = newName
End Function

'============================================
' 属性提取 (复用 Cls_PDM)
'============================================
Private Sub ExtractPartInfo(ByVal oprd As Object, ByRef pn As String, ByRef mass As Double, _
                            ByRef material As String, ByRef thickness As Double)
    pn = "": mass = 0: material = "": thickness = 0
    On Error Resume Next
    Dim p As New Cls_PDM
    Dim bl As Bomline
    bl = p.getBomLine(oprd)
    pn = bl.partNumber
    mass = bl.mass
    material = bl.material
    thickness = bl.thickness
    On Error GoTo 0
End Sub

'============================================
' 宏 1: 签出 (Check-Out)
'============================================
Sub CheckOut_Selection()
    Dim sel As Selection
    Set sel = CATIA.ActiveDocument.Selection
    If sel Is Nothing Or sel.count = 0 Then
        MsgBox "请先在结构树上选择要签出的零件!", vbExclamation, "签出"
        Exit Sub
    End If

    Dim curUser As String: curUser = CurrentUser()
    Dim okCnt As Long, conflict As String
    Dim i As Long
    Dim prod As Product, doc As Document, docPath As String
    Dim mPath As String, lPath As String, owner As String

    For i = 1 To sel.count
        If TypeName(sel.item(i).Value) = "Product" Then
            Set prod = sel.item(i).Value
            Set doc = prod.ReferenceProduct.Parent
            If doc Is Nothing Then GoTo NextSel
            docPath = doc.fullname
            If docPath = "" Then GoTo NextSel

            mPath = VaultMasterPath(doc.Name)
            lPath = LockPath(mPath)
            owner = ReadLock(lPath)

            If owner <> "" Then
                Dim oParts As Variant
                oParts = Split(owner, "|")
                Dim oUser As String, oTime As String
                oUser = oParts(0)
                If UBound(oParts) >= 1 Then oTime = oParts(1)
                If oUser <> curUser Then
                    conflict = conflict & "  - " & doc.Name & "  占用者: " & oUser & "  时间: " & oTime & vbCrLf
                    GoTo NextSel
                End If
            Else
                EnsureFolder Left$(mPath, InStrRev(mPath, "\") - 1)
                WriteLock lPath, curUser
            End If

            ' 解除本地工作区文件只读 (联动父装配由用户自行再签出)
            On Error Resume Next
            SetAttr docPath, vbNormal
            On Error GoTo 0
            okCnt = okCnt + 1
        End If
NextSel:
    Next i

    Dim msg As String
    If okCnt > 0 Then msg = "成功签出 " & okCnt & " 个零件 (已登记占用并解除本地只读)。" & vbCrLf
    If conflict <> "" Then msg = msg & vbCrLf & "以下零件被他人占用, 无法签出:" & vbCrLf & conflict
    If msg = "" Then msg = "未能签出任何零件。请确保选中的是已保存的有效零件节点。"
    MsgBox msg, vbInformation, "签出结果"
End Sub

'============================================
' 宏 2: 签入 (Check-In + 重量审计)
'============================================
Sub CheckIn_Unlocked()
    Dim docs As Documents
    Set docs = CATIA.Documents
    If docs.count = 0 Then Exit Sub

    Dim curUser As String: curUser = CurrentUser()
    Dim doc As Document, i As Long, dt As String
    Dim okCnt As Long, failMsg As String

    For i = 1 To docs.count
        Set doc = docs.item(i)
        If doc.fullname = "" Then GoTo NextDoc
        ' 仅处理零件/装配文档, 跳过目录(Catalog)/图纸(Drawing)等
        dt = TypeName(doc)
        If dt <> "PartDocument" And dt <> "ProductDocument" Then GoTo NextDoc
        ' 仅处理可写(已签出)的文档
        If (GetAttr(doc.fullname) And vbReadOnly) <> 0 Then GoTo NextDoc

        Dim pn As String, mass As Double, material As String, thickness As Double
        ExtractPartInfo doc.Product, pn, mass, material, thickness
        If pn = "" Then pn = Split(dir(doc.fullname), ".")(0)

        Dim rev As String: rev = NextRevFor(pn)
        Dim prevRev As String, prevMass As Double, lines As Long
        ReadLastRecord pn, prevRev, prevMass, lines
        Dim deltaG As Double
        If prevMass < 0 Then deltaG = 0 Else deltaG = (mass - prevMass) * 1000

        ' 弹窗填写修改备注
        Dim note As String
        note = InputBox("零件 [" & pn & "]  版本 [" & rev & "]" & vbCrLf & _
                        "本次质量: " & Format$(mass, "0.000") & " kg" & _
                        IIf(prevMass >= 0, "   ΔMass = " & Format$(deltaG, "+0.0;-0.0;0.0") & " g", "   (首次入库)") & _
                        vbCrLf & vbCrLf & "请填写修改备注:", "签入备注", "")
        If StrPtr(note) = 0 Then GoTo NextDoc   ' 用户取消
        If note = "" Then note = "(未填写)"

        ' 保存本地文件
        On Error Resume Next
        If doc.ReadOnly Then doc.SaveAs doc.fullname Else doc.Save
        If Err.Number <> 0 Then
            failMsg = failMsg & "  - " & doc.Name & " 保存失败: " & Err.Description & vbCrLf
            Err.Clear: On Error GoTo 0
            GoTo NextDoc
        End If
        On Error GoTo 0

        ' 归档旧主库 -> 覆盖主库 -> 重新只读
        Dim mPath As String: mPath = VaultMasterPath(doc.Name)
        Dim backup As String: backup = ArchiveToHistory(mPath, pn, rev)
        On Error Resume Next
        EnsureFolder Left$(mPath, InStrRev(mPath, "\") - 1)
        If dir(mPath) <> "" Then SetAttr mPath, vbNormal
        FileCopy doc.fullname, mPath
        SetAttr mPath, vbReadOnly
        SetAttr doc.fullname, vbReadOnly  ' re-lock local file after check-in
        On Error GoTo 0

        ' 写审计 + 释放锁
        AppendHistory pn, rev, curUser, prevMass, mass, deltaG, material, thickness, note, backup
        ReleaseLock LockPath(mPath)
        okCnt = okCnt + 1
NextDoc:
    Next i

    Dim msg As String
    If okCnt > 0 Then msg = "签入完成! 成功签入 " & okCnt & " 个零件 (已归档/覆盖主库/写入审计/释放锁)。" & vbCrLf
    If failMsg <> "" Then msg = msg & vbCrLf & "失败项:" & vbCrLf & failMsg
    If msg = "" Then msg = "没有可签入的文件 (所有文件均为只读, 未签出)。"
    MsgBox msg, vbInformation, "签入结果"
End Sub

'============================================
' 宏 3: 自检 (不依赖任何打开的文档)
' 验证: INI 配置 / 锁文件写读释放 / CSV 审计追加与解析 / 版本自增
' 用法: 工具->宏 直接运行, 期望全部 [PASS]
'============================================
Sub PDM_SelfTest()
    Dim tmpDir As String
    tmpDir = Environ("TEMP") & "\CLPDM_PDM_TEST"
    EnsureFolder tmpDir

    Dim rpt As String
    rpt = "PDM 自检报告" & vbCrLf & String$(42, "-") & vbCrLf

    ' 1. INI 配置检查
    Dim iniP As String
    iniP = PdmIniPath()
    If dir(iniP) <> "" Then
        rpt = rpt & "[PASS] 配置文件: " & iniP & vbCrLf
    Else
        rpt = rpt & "[FAIL] 配置文件不存在: " & iniP & vbCrLf
    End If
    rpt = rpt & "       MasterDir  = " & IniRead("Vault", "MasterDir", "(空)") & vbCrLf
    rpt = rpt & "       HistoryDir = " & HistoryDir() & vbCrLf
    rpt = rpt & "       CsvLogFile = " & IniRead("Vault", "CsvLogFile", "(空)") & vbCrLf

    ' 2. 锁文件生命周期
    Dim lk As String, owner As String, ok2 As Boolean
    lk = tmpDir & "\selftest.lock"
    WriteLock lk, CurrentUser()
    owner = ReadLock(lk)
    If Left$(owner, Len(CurrentUser())) = CurrentUser() Then ok2 = True
    ReleaseLock lk
    If dir(lk) <> "" Then ok2 = False
    If ok2 Then
        rpt = rpt & "[PASS] 锁文件 写入/读取/释放" & vbCrLf
    Else
        rpt = rpt & "[FAIL] 锁文件生命周期, 读回=[" & owner & "]" & vbCrLf
    End If

    ' 3. CSV 追加 + 解析 + 版本递增 (重定向到临时文件, 不污染真实日志)
    mTestCsv = tmpDir & "\selftest_log.csv"
    If dir(mTestCsv) <> "" Then Kill mTestCsv
    AppendHistory "TEST_9999", "A.01", CurrentUser(), -1, 1.25, 0, "DC01", 1.2, "first, with comma", "bak1"
    AppendHistory "TEST_9999", "A.02", CurrentUser(), 1.25, 1.205, -45, "DC01", 1.2, "add rib", "bak2"
    Dim rev As String, mass As Double, ln As Long
    ReadLastRecord "TEST_9999", rev, mass, ln
    If rev = "A.02" And Abs(mass - 1.205) < 0.0001 And ln = 2 Then
        rpt = rpt & "[PASS] CSV 追加/解析 (2行, 末条=A.02 / 1.205kg)" & vbCrLf
    Else
        rpt = rpt & "[FAIL] CSV: rev=[" & rev & "] mass=" & mass & " lines=" & ln & vbCrLf
    End If
    Dim nxt As String
    nxt = NextRevFor("TEST_9999")
    If nxt = "A.03" Then
        rpt = rpt & "[PASS] 版本自增 A.02 -> A.03" & vbCrLf
    Else
        rpt = rpt & "[FAIL] 版本递增结果: [" & nxt & "]" & vbCrLf
    End If
    mTestCsv = ""

    ' 4. 清理临时文件
    On Error Resume Next
    Kill tmpDir & "\selftest_log.csv"
    On Error GoTo 0

    MsgBox rpt, vbInformation, "PDM 自检"
End Sub
'============================================
' 宏 4: 重量历史报表 (ViewWeightHistory)
' 读取 PDM_History_Log.csv -> 按件号筛选 -> 导出 Excel
' 不依赖 Cls_XLM, 直接晚绑定 Excel; ΔMass 负值(减重)绿色/正值红色
'============================================
Sub ViewWeightHistory()
    Dim p As String
    p = CsvPath()
    If p = "" Or dir(p) = "" Then
        MsgBox "未找到审计日志: " & p & vbCrLf & "请先完成至少一次签入。", vbExclamation, "重量报表"
        Exit Sub
    End If

    Dim kw As String
    kw = Trim$(InputBox("输入零件号 (支持部分匹配, 留空 = 全部):", "重量历史报表 - 筛选", ""))
    If StrPtr(kw) = 0 Then Exit Sub

    ' 读取并筛选 CSV
    Dim f As Integer, line As String, arr As Variant
    Dim first As Boolean: first = True
    Dim rows() As Variant
    Dim n As Long: n = 0
    ReDim rows(1 To 200)
    Dim totalDelta As Double

    f = FreeFile
    Open p For Input As #f
    Do While Not EOF(f)
        Line Input #f, line
        If line = "" Then GoTo NR
        If first Then
            first = False
            GoTo NR
        End If
        arr = ParseCsvLine(line)
        If UBound(arr) >= 11 Then
            If kw = "" Or InStr(1, arr(1), kw, vbTextCompare) > 0 Then
                n = n + 1
                If n > UBound(rows) Then ReDim Preserve rows(1 To n + 200)
                rows(n) = arr
                totalDelta = totalDelta + val(arr(7))
            End If
        End If
NR:
    Loop
    Close #f

    If n = 0 Then
        MsgBox "没有匹配的审计记录。 (筛选词: [" & kw & "])", vbInformation, "重量报表"
        Exit Sub
    End If

    ' 启动/连接 Excel
    Dim xl As Object, wb As Object, ws As Object
    On Error Resume Next
    Set xl = GetObject(, "Excel.Application")
    On Error GoTo 0
    If xl Is Nothing Then
        On Error Resume Next
        Set xl = CreateObject("Excel.Application")
        On Error GoTo 0
    End If
    If xl Is Nothing Then
        MsgBox "未检测到 Excel, 无法导出报表。", vbCritical, "重量报表"
        Exit Sub
    End If

    Set wb = xl.Workbooks.Add
    Set ws = wb.Worksheets(1)
    ws.Name = "重量演变"

    ' 表头
    Dim hd As Variant
    hd = Array("序号", "零件号", "版本", "修改人", "签入时间", "修改前(kg)", "修改后(kg)", "ΔMass(g)", "材质", "料厚(mm)", "修改说明", "归档路径")
    Dim c As Long
    For c = 0 To UBound(hd)
        ws.Cells(1, c + 1).Value = hd(c)
        ws.Cells(1, c + 1).Font.Bold = True
        ws.Cells(1, c + 1).Interior.Color = 12632256   ' 浅灰
    Next c

    ' 数据行
    Dim r As Long, i As Long, d As Double
    r = 1
    For i = 1 To n
        arr = rows(i)
        r = r + 1
        ws.Cells(r, 1).Value = i
        ws.Cells(r, 2).Value = arr(1)
        ws.Cells(r, 3).Value = arr(2)
        ws.Cells(r, 4).Value = arr(3)
        ws.Cells(r, 5).Value = arr(4)
        ws.Cells(r, 6).Value = val(arr(5))
        ws.Cells(r, 7).Value = val(arr(6))
        d = val(arr(7))
        ws.Cells(r, 8).Value = d
        ws.Cells(r, 9).Value = arr(8)
        ws.Cells(r, 10).Value = val(arr(9))
        ws.Cells(r, 11).Value = arr(10)
        ws.Cells(r, 12).Value = arr(11)
        ' ΔMass 着色: 负=减重(绿) 正=增重(红)
        If d < 0 Then
            ws.Cells(r, 8).Font.Color = 32768
        ElseIf d > 0 Then
            ws.Cells(r, 8).Font.Color = 255
        End If
    Next i

    ' 合计行
    r = r + 1
    ws.Cells(r, 2).Value = "合计 ΔMass"
    ws.Cells(r, 2).Font.Bold = True
    ws.Cells(r, 8).Value = totalDelta
    ws.Cells(r, 8).Font.Bold = True
    If totalDelta < 0 Then ws.Cells(r, 8).Font.Color = 32768
    If totalDelta > 0 Then ws.Cells(r, 8).Font.Color = 255

    ' 美化: 数字格式 / 列宽 / 冻结首行 / 自动筛选
    ws.Columns("F:H").NumberFormat = "0.000"
    ws.Columns("J:J").NumberFormat = "0.0"
    ws.Columns("A:L").AutoFit
    ws.Range("A2").Select
    xl.ActiveWindow.FreezePanes = True
    ws.Range(ws.Cells(1, 1), ws.Cells(r - 1, 12)).AutoFilter

    xl.Visible = True
    xl.UserControl = True

    MsgBox "已导出 " & n & " 条记录到 Excel。" & vbCrLf & _
           "累计重量变化: " & Format$(totalDelta, "+0.0;-0.0;0.0") & " g" & vbCrLf & _
           "(表头已启用筛选, 可按零件号/修改人/版本二次过滤)", vbInformation, "重量报表"
End Sub


