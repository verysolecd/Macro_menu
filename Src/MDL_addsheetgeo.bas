
'{GP:4}
'{Ep:sheetgeo_Tree}
'{Caption:钣金几何集}
'{ControlTipText:创建基于模板的几何树}
'{BackColor:}

Option Explicit

Private m_Doc        As Document
Private m_workPrtDoc As PartDocument
Private m_prt        As part
Private m_sel        As Selection
Private Const mdlname As String = "MDL_addsheetgeo"

Sub sheetgeo_Tree()
    If Not KCL.existWkPrt(m_Doc, m_workPrtDoc, m_prt, m_sel) Then Exit Sub
    On Error GoTo ErrHandler

    Dim rootHBs As HybridBodies: Set rootHBs = m_prt.HybridBodies
    Dim mainGeo As HybridBody

    ' 2. 创建主几何集
    Set mainGeo = rootHBs.Add()
    mainGeo.Name = "GEO_sheet"

    ' 3. 批量创建一级工艺几何集
    Dim lv1Names As Variant
    lv1Names = Array("01_Profile", "02_Ribs", "03_Assy", "04_trim", "05_Pierce", "06_final part")

    Dim subHBs As HybridBodies: Set subHBs = mainGeo.HybridBodies
    Dim hbItem As HybridBody
    Dim i As Long
    For i = LBound(lv1Names) To UBound(lv1Names)
        Set hbItem = subHBs.Add()
        hbItem.Name = CStr(lv1Names(i))
    Next i

    ' 4. 批量创建二级工序子几何集
    AddSubGeoSets subHBs.item("01_Profile"), "FA_", 3
    AddSubGeoSets subHBs.item("04_trim"), "TR_", 3
    AddSubGeoSets subHBs.item("05_Pierce"), "PI_", 3

    m_prt.InWorkObject = mainGeo
    KCL.CatiaFreeze False
    Exit Sub

ErrHandler:
    MsgBox "创建几何树时发生错误：" & Err.Description, vbCritical, "错误"
End Sub

' --- 辅助函数：批量生成带编号的子几何集 ---
Private Sub AddSubGeoSets(ByVal parentHB As HybridBody, ByVal prefix As String, ByVal cnt As Long)
    Dim children As HybridBodies: Set children = parentHB.HybridBodies
    Dim idx As Long, subHB As HybridBody
    For idx = 1 To cnt
        Set subHB = children.Add()
        subHB.Name = prefix & Format$(idx, "00")
    Next idx
End Sub
