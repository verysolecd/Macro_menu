Attribute VB_Name = "MDL_addsheetgeo"

'{GP:4}
'{Ep:CATmain}
'{Caption:钣金几何集}
'{ControlTipText:创建基于模板的几何树}
'{BackColor:}

Option Explicit

Private m_Doc        As Document       ' 当前激活文档
Private m_workPrtDoc As PartDocument   ' 当前激活的零件文档
Private m_prt        As part           ' 当前激活的Part对象
Private m_Sel        As Selection      ' 选择集对象

Private Const m_PWC_PATH As String = "D:\catia\ENV\CAA\B30\Templates\catas\PWCs.CATPart"
Private Const m_PWC_NAME As String = "GEO_sheet"

Private Const mdlname As String = "MDL_addsheetgeo"

Sub CATmain()

    If Not KCL.isExists(m_PWC_PATH) Then
        sheetgeo_VB
    Else
        Cr_sheetGEO_from_PWC
    End If

End Sub

Sub sheetgeo_VB()
    If Not KCL.existWkPrt(m_Doc, m_workPrtDoc, m_prt, m_Sel) Then Exit Sub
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

Public Sub Cr_sheetGEO_from_PWC()
    If Not KCL.CanExecute("PartDocument,ProductDocument") Then Exit Sub
    If Not KCL.existWkPrt(m_Doc, m_workPrtDoc, m_prt, m_Sel) Then
        MsgBox "未检测到工作零件！请打开单个零件，或在总成中双击激活目标零件后再运行。", vbExclamation, "提示"
        Exit Sub
    End If

    If Not KCL.isExists(m_PWC_PATH) Then
        MsgBox "找不到模板文件：" & vbCrLf & m_PWC_PATH, vbCritical, "路径错误"
        Exit Sub
    End If

    ' 1. 防冲突检查：确保模板文件未在当前 CATIA 会话中打开
    CloseTemplateIfOpened m_PWC_PATH

    Dim factory As InstanceFactory
    Dim oInst As AnyObject

    On Error GoTo ErrHandler
    KCL.CatiaFreeze True

    ' 2. 将工作对象设为 MainBody（PartBody），实例化时顶级几何图形集会自动展开在 Part 根目录下
    Dim rootHBs As HybridBodies: Set rootHBs = m_prt.HybridBodies
    Dim mainGeo As HybridBody
    Set mainGeo = rootHBs.Add()
    mainGeo.Name = "GEO_sheet"
    m_prt.InWorkObject = mainGeo

    Set factory = m_prt.GetCustomerFactory("InstanceFactory")
    On Error Resume Next
    factory.EndInstanceFactory
    Err.Clear

    ' 3. 加载 PowerCopy 模板
    On Error GoTo FactoryLoadErr
    factory.BeginInstanceFactory m_PWC_NAME, m_PWC_PATH

    ' 4. 执行实例化（PowerCopy 无需且不能设置 InstantiationMode）
    On Error GoTo ErrHandler
    factory.BeginInstantiate
    Set oInst = factory.Instantiate
    factory.EndInstantiate
    factory.EndInstanceFactory

    m_prt.Update
    KCL.CatiaFreeze False
    CleanupRefs
    ' MsgBox "结构树模板 [" & m_PWC_NAME & "] 实例化完成！", vbInformation, "完成"
    Exit Sub

FactoryLoadErr:
    Dim fErrDesc As String: fErrDesc = Err.Description
    On Error Resume Next
    factory.EndInstanceFactory
    KCL.CatiaFreeze False
    CleanupRefs
    MsgBox "无法加载 pwc 模板 [" & m_PWC_NAME & "]：" & vbCrLf & fErrDesc, vbCritical, "模板加载错误"
    Exit Sub

ErrHandler:
    Dim errDesc As String: errDesc = Err.Description
    On Error Resume Next
    factory.EndInstantiate
    factory.EndInstanceFactory
    KCL.CatiaFreeze False
    CleanupRefs
    MsgBox "实例化 [" & m_PWC_NAME & "] 失败：" & errDesc & vbCrLf & _
           "请确认模板文件中是否存在名为 [" & m_PWC_NAME & "] 的 PowerCopy。", vbCritical, "运行错误"
End Sub

' --- 释放模块级文档对象引用 ---
Private Sub CleanupRefs()
    Set m_Sel = Nothing
    Set m_prt = Nothing
    Set m_workPrtDoc = Nothing
    Set m_Doc = Nothing
End Sub

' --- 检查并静默关闭已打开的模板文件，防止 InstanceFactory 冲突 ---
Private Sub CloseTemplateIfOpened(ByVal sPath As String)
    On Error Resume Next
    Dim doc As Document
    For Each doc In CATIA.Documents
        If StrComp(doc.FullName, sPath, vbTextCompare) = 0 Then
            doc.Close
            Exit For
        End If
    Next doc
    On Error GoTo 0
End Sub

