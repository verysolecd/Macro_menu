VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Cls_XLM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'
'* **单点维护表头**：通过 `Array(...)` 按顺序定义表头，无需手动数下标。
'* **全自动列映射**：新增 `AutoBuildColMaps`，自动根据表头关键字算出 `MapBOM`、`MapRV`、`MapGX` 的列号并填充底色与数据。
'* **代码精简纯净**：移除了冗余的旧方法 `inject_ary`，修复了 `Array` 下标从 0 开始导致的列数统计差异。

Option Explicit
Private hdr_bom As Variant
Private hdr_rv As Variant
Private hdr_gx As Variant
Private wsEVT As Cls_WsEvt
Private wb As Object
Private ws As Object
Private Const mdlname As String = "Cls_XLM"
Private Sub Class_Initialize()
    On Error Resume Next
    If gws Is Nothing Then
        Set xlApp = CreateObject("Excel.Application")
        Set gwb = xlApp.Workbooks.Add
        Set gws = gwb.ActiveSheet
        Set wb = gwb: Set ws = gws
        ws.Name = "bom"
    Else
        Set xlApp = GetObject("Excel.Application")
        Set wb = gwb: Set ws = gws
    End If
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
    Set wsEVT = New Cls_WsEvt
    wsEVT.Init wb
    iniarr
End Sub
' ==============================================================================
' 表头定义与列位置自动识别（修改 Excel 列顺序只需调整此处 Array 顺序）
' ==============================================================================
Private Sub iniarr()
    Dim hct As Long
    ' 1. 标准 BOM 表头（共 17 列）
    ReDim hdr_bom(1 To 18): hct = 0
    hct = hct + 1: hdr_bom(hct) = "No." & vbLf & "编号"             ' 第 1 列 (A)
    hct = hct + 1: hdr_bom(hct) = "Layout" & vbLf & "层级"          ' 第 2 列 (B)
    hct = hct + 1: hdr_bom(hct) = "PN" & vbLf & "零件号"            ' 第 3 列 (C) -> MapBOM.PN
    hct = hct + 1: hdr_bom(hct) = "Nomenclature" & vbLf & "英文名称" ' 第 4 列 (D) -> MapBOM.Nom
    hct = hct + 1: hdr_bom(hct) = "Definition" & vbLf & "中文名称"   ' 第 5 列 (E) -> MapBOM.Def
    hct = hct + 1: hdr_bom(hct) = "InstanceName" & vbLf & "实例名"   '  mapbom.inst
    hct = hct + 1: hdr_bom(hct) = "Picture" & vbLf & "图像"             ' 第 7 列 (G)
    hct = hct + 1: hdr_bom(hct) = "Quantity" & vbLf & "数量(PCS)"
    hct = hct + 1: hdr_bom(hct) = "Weight" & vbLf & "单质量"        '
    hct = hct + 1: hdr_bom(hct) = "sum_Weight" & vbLf & "总质量"    '
    hct = hct + 1: hdr_bom(hct) = "Material" & vbLf & "材料"        ' -> MapBOM.Mat
    hct = hct + 1: hdr_bom(hct) = "Thickness" & vbLf & "厚度(mm)"   ' -> MapBOM.Thk
    hct = hct + 1: hdr_bom(hct) = "UID"                             '  -> MapBOM.UID
    hct = hct + 1: hdr_bom(hct) = "Material" & vbLf & "材料"        '
    hct = hct + 1: hdr_bom(hct) = "Density" & vbLf & "密度(kg/m^3)" ' -> MapBOM.Dens
    hct = hct + 1: hdr_bom(hct) = "UTS" & vbLf & "抗拉(Mpa)"        '
    hct = hct + 1: hdr_bom(hct) = "YS" & vbLf & "屈服(Mpa)"         '
    hct = hct + 1: hdr_bom(hct) = "EL" & vbLf & "延伸率(%)"

    ' 2. 属性修订表 (RV) 表头（共 14 列：奇数原值，偶数修改）
    ReDim hdr_rv(1 To 15): hct = 0
    hct = hct + 1: hdr_rv(hct) = "零件号" & vbLf & "Partnumber"     ' 第 1 列 (A) 原值
    hct = hct + 1: hdr_rv(hct) = "更改" & vbLf & "件号"             ' 第 2 列 (B) -> MapRV.PN
    hct = hct + 1: hdr_rv(hct) = "英文名称" & vbLf & "Nomenclature" ' 第 3 列 (C) 原值
    hct = hct + 1: hdr_rv(hct) = "更改" & vbLf & "英文名"           ' 第 4 列 (D) -> MapRV.Nom
    hct = hct + 1: hdr_rv(hct) = "中文名称" & vbLf & "Definition"   ' 第 5 列 (E) 原值
    hct = hct + 1: hdr_rv(hct) = "更改" & vbLf & "中文名"           ' 第 6 列 (F) -> MapRV.Def
    hct = hct + 1: hdr_rv(hct) = "实例名" & vbLf & "InstanceName"   ' 第 7 列 (G) 原值
    hct = hct + 1: hdr_rv(hct) = "更改" & vbLf & "实例名"           ' 第 8 列 (H) -> MapRV.Inst
    hct = hct + 1: hdr_rv(hct) = "材料" & vbLf & "material"         ' 第 9 列 (I) 原值
    hct = hct + 1: hdr_rv(hct) = "定义" & vbLf & "材料"             ' 第 10 列 (J) -> MapRV.Mat
    hct = hct + 1: hdr_rv(hct) = "密度" & vbLf & "Density"          ' 第 11 列 (K) 原值
    hct = hct + 1: hdr_rv(hct) = "更改" & vbLf & "密度"             ' 第 12 列 (L) -> MapRV.Dens
    hct = hct + 1: hdr_rv(hct) = "质量" & vbLf & "Mass"             ' 第 13 列 (M) 只读
    hct = hct + 1: hdr_rv(hct) = "厚度" & vbLf & "Thickness"        ' 第 14 列 (N) 只读
    hct = hct + 1: hdr_rv(hct) = "UID"

    ' 3. GX 格式表头（共 20 列）
    ReDim hdr_gx(1 To 20): hct = 0
    hct = hct + 1: hdr_gx(hct) = "NO."                              ' 第 1 列 (A)
    hct = hct + 1: hdr_gx(hct) = "TIRE"                             ' 第 2 列 (B)
    hct = hct + 1: hdr_gx(hct) = ""                                 ' 第 3 列 (C)
    hct = hct + 1: hdr_gx(hct) = ""                                 ' 第 4 列 (D)
    hct = hct + 1: hdr_gx(hct) = ""                                 ' 第 5 列 (E)
    hct = hct + 1: hdr_gx(hct) = "PART NO."                         ' 第 6 列 (F) -> MapGX.PN
    hct = hct + 1: hdr_gx(hct) = "PART NAME"                        ' 第 7 列 (G) -> MapGX.Nom
    hct = hct + 1: hdr_gx(hct) = "中文名称"                         ' 第 8 列 (H) -> MapGX.Def
    hct = hct + 1: hdr_gx(hct) = "Drawing No"                       ' 第 9 列 (I)
    hct = hct + 1: hdr_gx(hct) = "Ver."                             ' 第 10 列 (J)
    hct = hct + 1: hdr_gx(hct) = "InstanceName" & vbLf & "实例名"   ' 第 11 列 (K)
    hct = hct + 1: hdr_gx(hct) = "UID"                              ' 第 12 列 (L)
    hct = hct + 1: hdr_gx(hct) = "MATERIAL"                         ' 第 13 列 (M) -> MapGX.Mat
    hct = hct + 1: hdr_gx(hct) = "图片"                             ' 第 14 列 (N)
    hct = hct + 1: hdr_gx(hct) = "QTY."                             ' 第 15 列 (O)
    hct = hct + 1: hdr_gx(hct) = "UNIT"                             ' 第 16 列 (P)
    hct = hct + 1: hdr_gx(hct) = "UNIT WEIGHT"                      ' 第 17 列 (Q)
    hct = hct + 1: hdr_gx(hct) = "重量来源"                         ' 第 18 列 (R)
    hct = hct + 1: hdr_gx(hct) = "MASS TOTAL"                       ' 第 19 列 (S)
    hct = hct + 1: hdr_gx(hct) = "UID"                              ' 第 20 列 (T) -> MapGX.UID
    Call AutoBuildColMaps
End Sub

Private Sub AutoBuildColMaps()
    Dim i As Long, txt As String
    Dim emptyMap As p2col_map
    MapBOM = emptyMap: MapRV = emptyMap: MapGX = emptyMap
    ' 1. 扫描标准 BOM（数组从 1 开始，i 即为真实列号）
    For i = LBound(hdr_bom) To UBound(hdr_bom)
        txt = CStr(hdr_bom(i))
        If InStr(txt, "零件号") > 0 Then MapBOM.PN = i
        If InStr(txt, "英文名称") > 0 Then MapBOM.Nom = i
        If InStr(txt, "中文名称") > 0 Then MapBOM.Def = i
        If InStr(txt, "材料") > 0 And MapBOM.Mat = 0 Then MapBOM.Mat = i
        If InStr(txt, "厚度") > 0 Then MapBOM.Thk = i
        If txt = "UID" Then MapBOM.UID = i
        If InStr(txt, "密度") > 0 Then MapBOM.Dens = i
        If InStr(txt, "实例名") > 0 Then MapBOM.Inst = i
    Next i
    
    ' 2. 扫描属性修订表 RV（匹配原值列 i，+1 即为右侧修改写入列）
    For i = LBound(hdr_rv) To UBound(hdr_rv)
        txt = CStr(hdr_rv(i))
        If InStr(txt, "Partnumber") > 0 Then MapRV.PN = i + 1
        If InStr(txt, "Nomenclature") > 0 Then MapRV.Nom = i + 1
        If InStr(txt, "Definition") > 0 Then MapRV.Def = i + 1
        If InStr(txt, "InstanceName") > 0 Then MapRV.Inst = i + 1
        If InStr(txt, "material") > 0 Then MapRV.Mat = i + 1
        If InStr(txt, "Density") > 0 Then MapRV.Dens = i + 1
        If txt = "UID" Then MapRV.UID = i
    Next i
    
    ' 3. 扫描 GX 格式 BOM（数组从 1 开始，i 即为真实列号）
    For i = LBound(hdr_gx) To UBound(hdr_gx)
        txt = CStr(hdr_gx(i))
        If txt = "PART NO." Then MapGX.PN = i
        If txt = "PART NAME" Then MapGX.Nom = i
        If txt = "中文名称" Then MapGX.Def = i
        If txt = "MATERIAL" Then MapGX.Mat = i
        If txt = "UID" Then MapGX.UID = i
        If InStr(txt, "实例名") > 0 Then MapGX.Inst = i
    Next i
End Sub

' ==============================================================================
' 表头设置与格式渲染
' ==============================================================================
Private Sub set_Header(ByVal header As Variant, Optional ByVal idxrow As Long = 2)
    Dim lastCol As Long
    lastCol = UBound(header) - LBound(header) + 1
    With ws
        .Range(.Cells(idxrow, 1), .Cells(idxrow, lastCol)).Value = header
        .Range(.Cells(idxrow, 1), .Cells(idxrow, lastCol)).Interior.Color = rgb(190, 190, 190)
    End With
End Sub
Private Sub RVbackColor()
    Dim mapcells As Variant
    mapcells = Array(0, MapRV.PN - 1, MapRV.Nom - 1, MapRV.Def - 1, _
                     MapRV.Inst - 1, MapRV.Mat - 1, MapRV.Dens - 1, 13, 14, MapRV.UID)
    Dim lastRow As Long: lastRow = ws.Cells(ws.rows.count, 1).End(xlUp).row
    Dim rowNb As Long, i As Long
    For rowNb = 2 To lastRow
        For i = 1 To UBound(mapcells)
            ws.Cells(rowNb, mapcells(i)).Interior.Color = rgb(190, 190, 190)
        Next i
    Next rowNb
End Sub
Public Sub clear_table()
    ws.UsedRange.ClearContents
End Sub
Public Sub setxlHead(ByVal s As String)
    Select Case s
        Case "bom": Call set_Header(hdr_bom, 1)
        Case "rv": Call set_Header(hdr_rv, 1): RVbackColor
        Case "gxbom": Call set_Header(hdr_gx, 4)
    End Select
End Sub
Public Sub freesheet()
    Set ws = Nothing
    Set gws = Nothing
    Set gwb = Nothing
    Set xlApp = Nothing
End Sub
' ==============================================================================
' 数据提取与注入
' ==============================================================================
Public Function extract_ary() As Variant
    Dim resultAry As Variant
    Dim cntx As Long, cnty As Long, idrow As Long, j As Long
    cntx = ws.Cells(ws.rows.count, 1).End(xlUp).row
    cnty = UBound(hdr_rv) - LBound(hdr_rv) + 1
    ReDim resultAry(1 To cntx, 1 To cnty)
    For idrow = 2 To cntx
        Dim tempArr As Variant
        tempArr = ws.rows(idrow).Resize(1, cnty).Value
        For j = 1 To cnty
            resultAry(idrow, j) = tempArr(1, j)
        Next j
    Next idrow
    extract_ary = resultAry
End Function
Private Sub LvMg()
    xlhide
    Dim row_num As Long, cell As Object, LVcol As Object
    With ws
        .Cells.ClearOutline
        .Outline.AutomaticStyles = False
        .Outline.SummaryRow = xlAbove
        .Outline.SummaryColumn = xlRight
        Set LVcol = .Columns(2)
        LVcol.HorizontalAlignment = xlLeft
    End With
    For row_num = 2 To ws.Cells(ws.rows.count, 2).End(xlUp).row
        Dim cell_value As Variant
        cell_value = ws.Cells(row_num, 2).Value
        If Not IsEmpty(cell_value) Then
            ws.rows(row_num).OutlineLevel = cell_value
        End If
    Next row_num
    For Each cell In ws.Range("B2:B" & ws.Cells(ws.rows.count, 2).End(xlUp).row)
        If Not IsEmpty(cell) Then
            cell.HorizontalAlignment = xlLeft
            If IsNumeric(cell.Value) Then
                cell.IndentLevel = cell.Value
            End If
        End If
    Next cell
End Sub
Public Sub push2XL_bom(ByVal arr2D As Variant, Optional ByVal startRow As Long = 2)
    xlhide
    Dim rowCount As Long: rowCount = UBound(arr2D, 1)
    Dim colCount As Long: colCount = UBound(arr2D, 2)
    Dim lastRow As Long: lastRow = rowCount + startRow - 1
    Call setxlHead("bom")
    With ws
        .Range(.Cells(startRow, 1), .Cells(lastRow, colCount)).Value = arr2D
        If lastRow >= 2 Then
        
        Dim tmass_col As Integer: tmass_col = 10
            With .Range(.Cells(startRow, tmass_col), .Cells(lastRow, tmass_col))
                .Formula = "=RC[-2]*RC[-1]"
                .NumberFormat = "0.000"
            End With
        End If
    End With
    Call LvMg
    ws.Name = "BOM_" & Format(Now, "yymmdd_hhmm")
End Sub
Public Sub push2XL_gxbom(ByVal arr2D As Variant, Optional ByVal startRow As Long = 5)
    xlhide
    Dim rowCount As Long: rowCount = UBound(arr2D, 1)
    Dim colCount As Long: colCount = UBound(arr2D, 2)
    Dim lastRow As Long: lastRow = rowCount + startRow - 1
    Call set_Header(hdr_gx, startRow - 1)
    With ws
        .Range(.Cells(startRow, 1), .Cells(lastRow, colCount)).Value = arr2D
        If lastRow >= 6 Then
            With .Range(.Cells(startRow, 19), .Cells(lastRow, 19))
                .Formula = "=RC[-2]*RC[-4]"
                .NumberFormat = "0.000"
            End With
        End If
    End With
    ws.Name = "GX_" & Format(Now, "yymmdd_hhmm")
End Sub
Public Sub push2XL_rvData(ByRef data() As Bomline, Optional ByVal startRow As Long = 2)
    xlhide
    Dim cnt As Long, col As Long, i As Long
    cnt = UBound(data)
    Dim targetCols As Variant
    targetCols = Array(MapRV.PN - 1, MapRV.Nom - 1, MapRV.Def - 1, _
                       MapRV.Inst - 1, MapRV.Mat - 1, MapRV.Dens - 1, 13, 14, MapRV.UID)
    Dim buffer() As Variant: ReDim buffer(1 To cnt, 1 To 1)
    startRow = 2
    Call setxlHead("rv")
    For col = 0 To UBound(targetCols)
        For i = 1 To cnt
            With data(i)
                Select Case col
                    Case 0: buffer(i, 1) = .partNumber
                    Case 1: buffer(i, 1) = .Nomenclature
                    Case 2: buffer(i, 1) = .Definition
                    Case 3: buffer(i, 1) = .InstanceName
                    Case 4: buffer(i, 1) = .material
                    Case 5: buffer(i, 1) = .Density
                    Case 6: buffer(i, 1) = .mass
                    Case 7: buffer(i, 1) = .thickness
                    Case 8: buffer(i, 1) = .UID
                End Select
            End With
        Next i
        ws.Cells(startRow, targetCols(col)).Resize(cnt, 1).Value = buffer
    Next col
    Call RVbackColor
    xlshow
End Sub
Public Sub push2XL_pic(ByVal irow As Long, ByVal pncol As Long, ByVal Piccol As Long, ByVal ipath As String)
    Dim i As Long, rng As Object, iPic As Object
    Dim cntrow As Long, PN As String, picpath As String
    ws.rows.RowHeight = 25
    cntrow = ws.Cells(ws.rows.count, 1).End(xlUp).row
    For i = irow To cntrow
        PN = ws.Cells(i, pncol).Value
         picpath = ipath & "\" & PN & ".jpg"
        If KCL.isExists(picpath) = False Then
            ws.Cells(i, Piccol).Value = "缺少图片" & picpath
        Else
            ws.Cells(i, Piccol).Value = ""
            Set iPic = ws.Shapes.AddPicture(picpath, False, True, 0, 0, -1, -1)
            Set rng = ws.Cells(i, Piccol)
            With iPic
                .LockAspectRatio = msoTrue
                Dim cellRatio As Double, imgRatio As Double
                cellRatio = rng.Width / rng.Height
                imgRatio = .Width / .Height
                If imgRatio > cellRatio Then
                    .Width = rng.Width * 0.9
                    .Top = rng.Top + (rng.Height - .Height) / 2
                    .Left = rng.Left
                Else
                    .Height = rng.Height * 0.8
                    .Top = rng.Top + (rng.Height - .Height) / 2
                    .Left = rng.Left + (rng.Width - .Width) / 2
                End If
                .Placement = xlMoveAndSize
            End With
        End If
    Next i
End Sub
' 在 Cls_XLM 末尾添加通用二维数组导出方法
Public Sub push2XL_raw(ByVal arr2D As Variant, Optional ByVal startRow As Long = 1)
    xlhide
    Dim r As Long: r = UBound(arr2D, 1) - LBound(arr2D, 1) + 1
    Dim c As Long: c = UBound(arr2D, 2) - LBound(arr2D, 2) + 1
    ws.Cells(startRow, 1).Resize(r, c).Value = arr2D
    ws.Name = "Raw_" & Format(Now, "hhmmss")
    xlshow
End Sub



Public Sub xlshow()
    xlApp.Visible = True
    With xlApp.Windows(1)
        .WindowState = xlNormal
        .Width = 1080
        .Height = .Width * 0.618
    End With
    With xlApp
        .ScreenUpdating = True
        .Calculation = xlCalculationAutomatic
        .EnableEvents = True
    End With
End Sub
Public Sub xlhide()
    With xlApp
        .ScreenUpdating = False
        .Calculation = xlCalculationManual
        .EnableEvents = False
    End With
    xlApp.Visible = False
End Sub



