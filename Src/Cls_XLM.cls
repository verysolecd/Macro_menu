VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Cls_XLM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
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
        Set xlApp = GetObject(, "Excel.Application")
        If xlApp Is Nothing Then
            Err.Clear
            Set xlApp = CreateObject("Excel.Application")
        End If
        ' 若 Excel 里尚未打开任何工作簿（包括刚新建的进程），则新建一个并命名为 bom
        If xlApp.Workbooks.count = 0 Then
            Set gwb = xlApp.Workbooks.Add
            Set gws = gwb.ActiveSheet
            gws.Name = "bom"
        Else
            ' 已打开外部工作簿时，直接绑定当前活动工作表，且保留原工作表名不篡改
            Set gwb = xlApp.ActiveWorkbook
            Set gws = xlApp.ActiveSheet
        End If
        Set wb = gwb: Set ws = gws
    Else
        Set wb = gws.Parent
        Set gwb = wb
        Set ws = gws
        Set xlApp = wb.Parent
    End If
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
    
    Set wsEVT = New Cls_WsEvt
    wsEVT.Init wb
    init_Bomhdr
End Sub

' ==============================================================================
' 表头定义与列位置自动识别（修改 Excel 列顺序只需调整此处 Array 顺序）
' ==============================================================================
Private Sub init_Bomhdr()
    Dim hct As Long
    ' 1. 标准 BOM 表头
    ReDim hdr_bom(1 To 17): hct = 0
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
    hct = hct + 1: hdr_gx(hct) = ""                                 ' 第 12 列 (L)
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

Public Sub AutoBuildColMaps()
    Dim i As Long, txt As String
    Dim emptyMap As p2col_map
    MapBOM = emptyMap: MapRV = emptyMap: MapGX = emptyMap
    ' 1. 扫描标准 BOM（数组从 1 开始，i 即为真实列号）
    For i = LBound(hdr_bom) To UBound(hdr_bom)
        txt = CStr(hdr_bom(i))
        If InStr(txt, "零件号") > 0 Then MapBOM.pn = i
        If InStr(txt, "英文名称") > 0 Then MapBOM.nom = i
        If InStr(txt, "中文名称") > 0 Then MapBOM.def = i
        If InStr(txt, "材料") > 0 And MapBOM.mat = 0 Then MapBOM.mat = i
        If InStr(txt, "厚度") > 0 Then MapBOM.thk = i
        If txt = "UID" Then MapBOM.UID = i
        If InStr(txt, "密度") > 0 Then MapBOM.dens = i
        If InStr(txt, "实例名") > 0 Then MapBOM.inst = i
    Next i
    
    ' 2. 扫描属性修订表 RV（匹配原值列 i，+1 即为右侧修改写入列）
    For i = LBound(hdr_rv) To UBound(hdr_rv)
        txt = CStr(hdr_rv(i))
        If InStr(txt, "Partnumber") > 0 Then MapRV.pn = i + 1
        If InStr(txt, "Nomenclature") > 0 Then MapRV.nom = i + 1
        If InStr(txt, "Definition") > 0 Then MapRV.def = i + 1
        If InStr(txt, "InstanceName") > 0 Then MapRV.inst = i + 1
        If InStr(txt, "material") > 0 Then MapRV.mat = i + 1
        If InStr(txt, "Density") > 0 Then MapRV.dens = i + 1
        If txt = "UID" Then MapRV.UID = i
    Next i
    
    ' 3. 扫描 GX 格式 BOM（数组从 1 开始，i 即为真实列号）
    For i = LBound(hdr_gx) To UBound(hdr_gx)
        txt = CStr(hdr_gx(i))
        If txt = "PART NO." Then MapGX.pn = i
        If txt = "PART NAME" Then MapGX.nom = i
        If txt = "中文名称" Then MapGX.def = i
        If txt = "MATERIAL" Then MapGX.mat = i
        If txt = "UID" Then MapGX.UID = i
        If InStr(txt, "实例名") > 0 Then MapGX.inst = i
    Next i
End Sub
Private Sub EnsureTargetSheet()
    On Error Resume Next
    Set xlApp = GetObject(, "Excel.Application")
    If xlApp Is Nothing Then
        Err.Clear: Set xlApp = CreateObject("Excel.Application")
    End If
    If xlApp.Workbooks.count = 0 Then
        Set wb = xlApp.Workbooks.Add
        Set ws = wb.ActiveSheet
    Else
        Set wb = xlApp.ActiveWorkbook
        Dim actWs As Object: Set actWs = wb.ActiveSheet
        Dim hasUID As Boolean: hasUID = False
        If MapBOM.UID > 0 Then hasUID = (Trim$(CStr(actWs.Cells(1, MapBOM.UID).Value)) = "UID")
        If Not hasUID And MapGX.UID > 0 Then hasUID = (Trim$(CStr(actWs.Cells(4, MapGX.UID).Value)) = "UID")
        If Not hasUID And MapRV.UID > 0 Then hasUID = (Trim$(CStr(actWs.Cells(1, MapRV.UID).Value)) = "UID")
        If hasUID Then Set ws = actWs Else Set ws = wb.sheets.Add
    End If
    Set gwb = wb: Set gws = ws
    If wsEVT Is Nothing Then
        Set wsEVT = New Cls_WsEvt
        wsEVT.Init wb
    End If
    On Error GoTo 0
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
    mapcells = Array(0, MapRV.pn - 1, MapRV.nom - 1, MapRV.def - 1, _
                     MapRV.inst - 1, MapRV.mat - 1, MapRV.dens - 1, 13, 14, MapRV.UID)
    Dim lastRow As Long: lastRow = ws.Cells(ws.rows.count, 1).End(xlUp).row
    Dim rowNb As Long, i As Long
    For rowNb = 2 To lastRow
        For i = 1 To UBound(mapcells)
            ws.Cells(rowNb, mapcells(i)).Interior.Color = rgb(190, 190, 190)
        Next i
    Next rowNb
End Sub
Public Sub clear_table()
    On Error Resume Next
    ws.UsedRange.ClearContents
    ws.Cells.Clear     ' 1. 清除所有单元格内容、公式、背景色与边框
    ws.Cells.ClearOutline     ' 2. 清除之前 BOM 遗留的层级分组折叠线（Outline）
    Dim shp As Object      ' 3. 清除之前截图导出的所有浮动图片对象
    For Each shp In ws.Shapes
        shp.Delete
    Next shp
    On Error GoTo 0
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
'Private Sub LvMg()
'    xlhide
'    Dim row_num As Long, cell As Object, LVcol As Object
'    With ws
'        .Cells.ClearOutline
'        .Outline.AutomaticStyles = False
'        .Outline.SummaryRow = xlAbove
'        .Outline.SummaryColumn = xlRight
'        Set LVcol = .Columns(2)
'        LVcol.HorizontalAlignment = xlLeft
'    End With
'    For row_num = 2 To ws.Cells(ws.rows.count, 2).End(xlUp).row
'        Dim cell_value As Variant
'        cell_value = ws.Cells(row_num, 2).Value
'        If Not IsEmpty(cell_value) Then
'            ws.rows(row_num).OutlineLevel = cell_value
'        End If
'    Next row_num
'    For Each cell In ws.Range("B2:B" & ws.Cells(ws.rows.count, 2).End(xlUp).row)
'        If Not IsEmpty(cell) Then
'            cell.HorizontalAlignment = xlLeft
'            If IsNumeric(cell.Value) Then
'                cell.IndentLevel = cell.Value
'            End If
'        End If
'    Next cell
'End Sub

Private Sub LvMg()
    Dim lastRow As Long: lastRow = ws.Cells(ws.rows.count, 2).End(xlUp).row
    If lastRow < 2 Then Exit Sub
    With ws
        .Cells.ClearOutline
        .Outline.AutomaticStyles = False
        .Outline.SummaryRow = xlAbove
        .Outline.SummaryColumn = xlRight
        .Columns(2).HorizontalAlignment = xlLeft
    End With
    ' 一次性将层级列读入内存数组，减少一半 COM 读取通信
    Dim lvArr As Variant: lvArr = ws.Range("B2:B" & lastRow).Value
    Dim i As Long, lvVal As Variant
    For i = 1 To UBound(lvArr, 1)
        lvVal = lvArr(i, 1)
        If IsNumeric(lvVal) And Not IsEmpty(lvVal) Then
            ws.rows(i + 1).OutlineLevel = CLng(lvVal)
            ws.Cells(i + 1, 2).IndentLevel = CLng(lvVal)
        End If
    Next i
End Sub

Public Sub push2XL_bom(ByRef bomlns() As Bomline, Optional ByVal startRow As Long = 2)
    EnsureTargetSheet
    xlhide
    clear_table
    Dim arr2D As Variant: arr2D = trans_bomstd(bomlns)
    Dim rowCount As Long: rowCount = UBound(arr2D, 1)
    Dim colCount As Long: colCount = UBound(arr2D, 2)
    Dim lastRow As Long: lastRow = rowCount + startRow - 1
    Call setxlHead("bom")
    With ws
        .Range(.Cells(startRow, 1), .Cells(lastRow, colCount)).Value = arr2D
        If lastRow >= startRow Then
        Dim t_col: t_col = 10
            With .Range(.Cells(startRow, t_col), .Cells(lastRow, t_col))
                .Formula = "=RC[-2]*RC[-1]"
                .NumberFormat = "0.000"
            End With
        End If
        .Columns(MapBOM.UID).Hidden = True
    End With
    Call LvMg
    ws.Name = "BOM_" & Format(Now, "yymmdd_hhmm")
End Sub

Public Sub push2XL_gxbom(ByRef bomlns() As Bomline, Optional ByVal startRow As Long = 5)
    EnsureTargetSheet
    xlhide
    clear_table
    Dim arr2D As Variant: arr2D = trans_bomgx(bomlns)
    Dim rowCount As Long: rowCount = UBound(arr2D, 1)
    Dim colCount As Long: colCount = UBound(arr2D, 2)
    Dim lastRow As Long: lastRow = rowCount + startRow - 1
    Call set_Header(hdr_gx, startRow - 1)
    With ws
        .Range(.Cells(startRow, 1), .Cells(lastRow, colCount)).Value = arr2D
        If lastRow >= startRow Then
         Dim t_col: t_col = 19
            With .Range(.Cells(startRow, t_col), .Cells(lastRow, t_col))
                .Formula = "=RC[-2]*RC[-4]"
                .NumberFormat = "0.000"
            End With
        End If
        .Columns(MapGX.UID).Hidden = True
    End With
    ws.Name = "GX_" & Format(Now, "yymmdd_hhmm")
End Sub

' 高性能批量插图：仅调整数据区行高 + 缓存列宽减少 COM 布局重算
Public Sub push2XL_pic(ByVal irow As Long, ByVal pncol As Long, ByVal Piccol As Long, ByVal ipath As String)
    Dim cntrow As Long: cntrow = ws.Cells(ws.rows.count, pncol).End(xlUp).row
    If cntrow < irow Then Exit Sub
    ' 仅设置数据区域行高，避免修改百万行全局行高
    ws.Range(ws.rows(irow), ws.rows(cntrow)).rowHeight = 35
    Dim colWidth As Double: colWidth = ws.Cells(irow, Piccol).Width
    Dim rowHeight As Double: rowHeight = ws.Cells(irow, Piccol).Height
    Dim cellRatio As Double: cellRatio = colWidth / rowHeight
    
    Dim pnArr As Variant: pnArr = ws.Range(ws.Cells(irow, pncol), ws.Cells(cntrow, pncol)).Value
    Dim i As Long, pn As String, picpath As String
    Dim rng As Object, iPic As Object, imgRatio As Double
    
    For i = 1 To UBound(pnArr, 1)
        pn = Trim$(CStr(pnArr(i, 1)))
        picpath = ipath & "\" & pn & ".jpg"
        Set rng = ws.Cells(irow + i - 1, Piccol)
        If Not KCL.isExists(picpath) Then
            rng.Value = "缺少图片"
        Else
            rng.Value = ""
            Set iPic = ws.Shapes.AddPicture(picpath, False, True, rng.Left, rng.Top, -1, -1)
            With iPic
                .LockAspectRatio = msoTrue
                imgRatio = .Width / .Height
                If imgRatio > cellRatio Then
                    .Width = colWidth * 0.9
                    .Top = rng.Top + (rowHeight - .Height) / 2
                Else
                    .Height = rowHeight * 0.85
                    .Left = rng.Left + (colWidth - .Width) / 2
                End If
                .Placement = xlMoveAndSize
            End With
        End If
    Next i
End Sub

' ==============================================================================
' 私有数据转换：Bomline() → 标准 BOM 二维数组
' ==============================================================================
Private Function trans_bomstd(ByRef bomlns() As Bomline) As Variant
    Dim rowCount As Long: rowCount = UBound(bomlns)
    Dim colCount As Long: colCount = UBound(hdr_bom)
    Dim arr2D As Variant: ReDim arr2D(1 To rowCount, 1 To colCount)
    Dim i As Long
    For i = 1 To rowCount
        With bomlns(i)
            arr2D(i, 1) = i                     ' No. 编号
            arr2D(i, 2) = .level                ' Layout 层级
            arr2D(i, MapBOM.pn) = .partNumber
            arr2D(i, MapBOM.nom) = .Nomenclature
            arr2D(i, MapBOM.def) = .Definition
            arr2D(i, MapBOM.inst) = .InstanceName
            arr2D(i, 8) = .Quantity
            arr2D(i, 9) = .mass
            arr2D(i, MapBOM.mat) = .material
            arr2D(i, MapBOM.thk) = .thickness
            arr2D(i, MapBOM.UID) = .UID
            arr2D(i, MapBOM.dens) = .Density
        End With
    Next i
    trans_bomstd = arr2D
End Function

' ==============================================================================
' 私有数据转换：Bomline() → GX 格式 BOM 二维数组
' ==============================================================================
Private Function trans_bomgx(ByRef bomlns() As Bomline) As Variant
    Dim rowCount As Long: rowCount = UBound(bomlns)
    Dim colCount As Long: colCount = UBound(hdr_gx)
    Dim arr2D As Variant: ReDim arr2D(1 To rowCount, 1 To colCount)
    Dim i As Long
    For i = 1 To rowCount
        With bomlns(i)
            arr2D(i, 1) = i
            arr2D(i, 2) = IIf(.level = 1, 1, "")
            arr2D(i, 3) = IIf(.level = 2, 2, "")
            arr2D(i, 4) = IIf(.level = 3, 3, "")
            arr2D(i, 5) = IIf(.level = 4, 4, "")
            arr2D(i, MapGX.pn) = .partNumber
            arr2D(i, MapGX.nom) = .Nomenclature
            arr2D(i, MapGX.def) = .Definition
            If MapGX.inst > 0 Then arr2D(i, MapGX.inst) = .InstanceName
            arr2D(i, MapGX.mat) = .material
            arr2D(i, 15) = .Quantity
            arr2D(i, 16) = "PCS"
            arr2D(i, 17) = .mass * 1000
            arr2D(i, 18) = "Calculated"
            arr2D(i, MapGX.UID) = .UID
        End With
    Next i
    trans_bomgx = arr2D
End Function

Public Sub push2XL_rvData(ByRef data() As Bomline, Optional ByVal startRow As Long = 2)
    EnsureTargetSheet
    xlhide
    Dim cnt As Long, col As Long, i As Long
    cnt = UBound(data)
    Dim targetCols As Variant
    targetCols = Array(MapRV.pn - 1, MapRV.nom - 1, MapRV.def - 1, _
                       MapRV.inst - 1, MapRV.mat - 1, MapRV.dens - 1, 13, 14, MapRV.UID)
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

