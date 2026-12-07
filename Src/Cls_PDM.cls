VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Cls_PDM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Type PropResult
    obj As Object
    Value As Variant
    IsValid As Boolean
End Type
Public Event ProductChanged()
' 私有变量
Private mProduct As Object          ' 存储当前产品
Private mSelection As Object        ' 存储当前选择集
Private m_RvPnMap As Object         ' RW_Revise 去重映射：PN -> 同 PN 第一层子实例集合 (Collection)
' 变量及辅助数组 (Updated for Array Storage)
Private tempboms() As Bomline       ' Dynamic array for Bomlines
Private tempboms_count As Long        ' Current count of items
Private Const CHUNK_SIZE As Long = 150 ' Array growth chunk size
'-------------------------------------------------------
Private EKL_STR As String 'As String '= "let lst(list) set lst=Part_info\iBodys let V (Volume) V=0 let i(integer) i=1 for i while i<=lst.Size() {V=V+smartVolume(lst.GetItem(i)) i=i+1} Part_info\sumVol =V"
Private Const ekl1 As String = "let lst(list) set lst=Part_info\iBodys let V (Volume) V=0 let i(integer) i=1"
Private Const ekl2 As String = " for i while i<=lst.Size() {V=V+smartVolume(lst.GetItem(i)) i=i+1} Part_info\sumVol =V"
Private Const mdlname As String = "Cls_PDM"
Private Sub Class_Initialize()
    On Error Resume Next
    Set g_allPN = KCL.InitDic ' 保持与全局变量同步
    Set mProduct = Nothing
    tempboms_count = 0
    ReDim tempboms(1 To CHUNK_SIZE)
    If CATIA.Documents.count > 0 Then
        Set mSelection = CATIA.ActiveDocument.Selection
        mSelection.Clear
        Set rootDoc = CATIA.ActiveDocument
        Set rootPrd = CATIA.ActiveDocument.Product
        If Not rootPrd Is Nothing Then rootPrd.ApplyWorkMode (3)
    End If
    On Error GoTo 0
End Sub

'以下是读取类函数===============================

Public Property Get CurrentProduct() As Object
    Set CurrentProduct = mProduct
End Property
Public Property Set CurrentProduct(ByVal newProduct As Object)
    Set mProduct = newProduct
    RaiseEvent ProductChanged
End Property
' 统一获取属性/参数的值
' 返回：PropResult 类型 (Obj, Value, IsValid)
Private Function GetPropertyValue(ByVal Collection As Object, ByVal ItemIdentifier As Variant) As PropResult
    On Error Resume Next
    Dim result As PropResult
    Set result.obj = Collection.item(ItemIdentifier)
    If Err.Number = 0 And Not result.obj Is Nothing Then
        result.Value = result.obj.Value
        result.IsValid = True
    Else
        Set result.obj = Nothing
        result.Value = "__"
        result.IsValid = False
    End If
    GetPropertyValue = result
    On Error GoTo 0
End Function
'---------------------------------------------------------------------------------------
' BOM 生成核心逻辑
'---------------------------------------------------------------------------------------
' Helper to add item to array with auto-resize
Private Sub pushBOM(item As Bomline)
    tempboms_count = tempboms_count + 1
    If tempboms_count > UBound(tempboms) Then
        ReDim Preserve tempboms(1 To tempboms_count + CHUNK_SIZE)
    End If
    tempboms(tempboms_count) = item
End Sub
' 获取产品基本属性信息 (返回 Bomline)
Public Function getBomLine(ByVal oprd As Object) As Bomline
    Dim item As Bomline
    Dim refPrd: Set refPrd = oprd.ReferenceProduct
    Dim userProps As Object: Set userProps = refPrd.UserRefProperties
    With item
        .partNumber = refPrd.partNumber
        .Nomenclature = refPrd.Nomenclature
        .Definition = refPrd.Definition
        .InstanceName = oprd.Name
        .material = GetPropertyValue(userProps, "Material").Value
        .Density = val(GetPropertyValue(userProps, "Density").Value)
        .mass = val(GetPropertyValue(userProps, "Mass").Value)
        .thickness = val(GetPropertyValue(userProps, "Thickness").Value)
        .Quantity = QtyinLV(oprd)
        ' 生成复合唯一锚点：文件路径|当前零件号
        On Error Resume Next
        Dim docPath As String
        docPath = refPrd.Parent.fullname
        If Err.Number <> 0 Or docPath = "" Then docPath = "UnsavedDoc"
        .UID = docPath & "|" & refPrd.partNumber
        On Error GoTo 0
    End With
    getBomLine = item
End Function
'' 3. 全树 BOM 双向同步回写（支持任意层级、Component 与实例名同步）
'' 参数 dictSyncMap: Key = AnchorKey (FullName|OldPN), Value = Array(NewPN, NewNom, NewDef, NewMat, NewDens, NewThk, ExcelRow)
'Public Function SyncBomToCatia(ByVal rootPrd As Object, ByVal dictSyncMap As Object, _
'                               ByVal xlWs As Object, ByVal anchorCol As Long, _
'                               Optional ByVal syncInstName As Boolean = True) As String
'    On Error Resume Next
'    rootPrd.ApplyWorkMode DESIGN_MODE
'    On Error GoTo 0
'    Dim dictDone As Object: Set dictDone = KCL.InitDic(vbBinaryCompare)
'    Dim okCnt As Long: okCnt = 0
'    Dim errMsg As String: errMsg = ""
'    ' 【修复点1】先同步顶层根节点本身（对应 BOM 表第一行 Level=1）
'    Dim rootDocPath As String, rootKey As String
'    On Error Resume Next
'    rootDocPath = rootPrd.ReferenceProduct.Parent.fullname
'    If Err.Number <> 0 Or rootDocPath = "" Then rootDocPath = "UnsavedDoc"
'    On Error GoTo 0
'    rootKey = rootDocPath & "|" & rootPrd.ReferenceProduct.partNumber
'    If dictSyncMap.Exists(rootKey) Then
'        Dim rData As Variant: rData = dictSyncMap(rootKey)
'        Dim rNewPN As String: rNewPN = Trim$(CStr(rData(1)))
'        dictDone.Add rootKey, True
'        If modatt(rootPrd, rData) Then
'            okCnt = okCnt + 1
'            If rNewPN <> "" And Not xlWs Is Nothing Then
'                xlWs.Cells(CLng(rData(7)), anchorCol).Value = rootDocPath & "|" & rNewPN
'            End If
'        End If
'    End If
'    ' 【修复点2】再递归同步所有子节点
'    TraverseAndApply rootPrd, dictSyncMap, dictDone, xlWs, anchorCol, syncInstName, okCnt, errMsg
'    Call Assmass(rootPrd)
'    On Error Resume Next
'    rootPrd.Update
'    On Error GoTo 0
'    ' 如果更新数为 0，给出第一条锚点对比信息方便直接排查原因
'    If okCnt = 0 Then
'        Dim sampleExcelKey As String: sampleExcelKey = ""
'        If dictSyncMap.count > 0 Then sampleExcelKey = dictSyncMap.keys()(0)
'        SyncBomToCatia = "匹配到 0 个节点！请核对锚点是否一致：" & vbCrLf & _
'                         "CATIA根节点锚点：[" & rootKey & "]" & vbCrLf & _
'                         "Excel首行锚点：[" & sampleExcelKey & "]"
'    Else
'        SyncBomToCatia = "成功同步 " & okCnt & " 个零部件！" & IIf(errMsg <> "", vbCrLf & "以下条目存在冲突或只读：" & vbCrLf & errMsg, "")
'    End If
'End Function

' 3. 全树 BOM 双向同步回写（支持任意层级、Component 与实例名同步）
' 参数 dictSyncMap: Key = AnchorKey (FullName|OldPN), Value = Array(NewPN, NewNom, NewDef, NewMat, NewDens, NewThk, ExcelRow)
Public Function SyncBomToCatia(ByVal rootPrd As Object, ByVal dictSyncMap As Object, _
                               ByVal xlWs As Object, ByVal anchorCol As Long, _
                               Optional ByVal syncInstName As Boolean = True) As String
    On Error Resume Next
    rootPrd.ApplyWorkMode DESIGN_MODE
    On Error GoTo 0
    Dim dictDone As Object: Set dictDone = KCL.InitDic(vbBinaryCompare)
    Dim okCnt As Long: okCnt = 0
    Dim errMsg As String: errMsg = ""
    ' 【修复点1】先同步顶层根节点本身（对应 BOM 表第一行 Level=1）
    Dim rootDocPath As String, rootKey As String
    On Error Resume Next
    rootDocPath = rootPrd.ReferenceProduct.Parent.fullname
    If Err.Number <> 0 Or rootDocPath = "" Then rootDocPath = "UnsavedDoc"
    On Error GoTo 0
    rootKey = rootDocPath & "|" & rootPrd.ReferenceProduct.partNumber
     If dictSyncMap.Exists(rootKey) Then
            Dim rInfo As Cls_PropInfo: Set rInfo = dictSyncMap(rootKey)
            Dim rNewPN As String: rNewPN = Trim$(rInfo.PN)
            dictDone.Add rootKey, True
            If modatt(rootPrd, rInfo) Then
                okCnt = okCnt + 1
                If rNewPN <> "" And Not xlWs Is Nothing Then
                    xlWs.Cells(rInfo.ExcelRow, anchorCol).Value = rootDocPath & "|" & rNewPN
                End If
            End If
        End If
    ' 【修复点2】再递归同步所有子节点
    TraverseAndApply rootPrd, dictSyncMap, dictDone, xlWs, anchorCol, syncInstName, okCnt, errMsg
    Call Assmass(rootPrd)
    On Error Resume Next
    rootPrd.Update
    On Error GoTo 0
    If okCnt = 0 Then     ' 如果更新数为 0，给出第一条锚点对比信息方便直接排查原因
        Dim sampleExcelKey As String: sampleExcelKey = ""
        If dictSyncMap.count > 0 Then sampleExcelKey = dictSyncMap.keys()(0)
        SyncBomToCatia = "匹配到 0 个节点！请核对锚点是否一致：" & vbCrLf & _
                         "CATIA根节点锚点：[" & rootKey & "]" & vbCrLf & _
                         "Excel首行锚点：[" & sampleExcelKey & "]"
    Else
        SyncBomToCatia = "成功同步 " & okCnt & " 个零部件！" & IIf(errMsg <> "", vbCrLf & "以下条目存在冲突或只读：" & vbCrLf & errMsg, "")
    End If
End Function


Private Sub TraverseAndApply(ByVal oprd As Object, ByVal dictSyncMap As Object, ByRef dictDone As Object, _
                             ByVal xlWs As Object, ByVal anchorCol As Long, ByVal syncInstName As Boolean, _
                             ByRef okCnt As Long, ByRef errMsg As String)
    Dim children As Products: Set children = oprd.Products
    If children.count = 0 Then Exit Sub
    Dim dictInstIdx As Object: Set dictInstIdx = KCL.InitDic(vbBinaryCompare)
    Dim i As Long
    For i = 1 To children.count
        Dim child As Object: Set child = children.item(i)
        Dim refPrd As Object: Set refPrd = child.ReferenceProduct
        Dim docPath As String, curKey As String
        On Error Resume Next
        docPath = refPrd.Parent.fullname
        If Err.Number <> 0 Or docPath = "" Then docPath = "UnsavedDoc"
        On Error GoTo 0
        curKey = docPath & "|" & refPrd.partNumber
        
        
        If dictSyncMap.Exists(curKey) Then
            Dim rowInfo As Cls_PropInfo: Set rowInfo = dictSyncMap(curKey)
            Dim newPN As String: newPN = Trim$(rowInfo.PN)
            ' A. Reference 属性仅更新一次（防止多实例重复修改）
            If Not dictDone.Exists(curKey) Then
                dictDone.Add curKey, True
                If modatt(child, rowInfo) Then
                    okCnt = okCnt + 1
                    ' 同步刷新 Excel 中的 AnchorKey，支持连续多次修改回写
                    If newPN <> "" And Not xlWs Is Nothing Then
                        xlWs.Cells(rowInfo.ExcelRow, anchorCol).Value = docPath & "|" & newPN
                    End If
                Else
                    errMsg = errMsg & "- [" & newPN & "] 修改失败（同级可能重名或文件只读）" & vbCrLf
                End If
         End If
  
            
            ' B. 同步更新结构树实例名 (如 Comp1.1 -> NewPN.1)
            If syncInstName And newPN <> "" Then
                Dim idx As Long
                If dictInstIdx.Exists(newPN) Then
                    idx = dictInstIdx(newPN) + 1
                    dictInstIdx(newPN) = idx
                Else
                    idx = 1
                    dictInstIdx.Add newPN, idx
                End If
                On Error Resume Next
                child.Name = newPN & "." & idx
                On Error GoTo 0
            End If
        End If
        If child.Products.count > 0 Then
            TraverseAndApply child, dictSyncMap, dictDone, xlWs, anchorCol, syncInstName, okCnt, errMsg
        End If
    Next i
End Sub
' 递归计算并更新产品及其子产品的总质量 (恢复并优化版)
Public Function Assmass(ByVal oprd As Object) As Double
    Dim children As Products: Set children = oprd.Products
    Dim totalMass As Double: totalMass = 0
    Dim i As Long
    On Error Resume Next
    If children.count > 0 Then
        For i = 1 To children.count
            totalMass = totalMass + Assmass(children.item(i))
        Next
        oprd.ReferenceProduct.UserRefProperties.item("Mass").Value = totalMass
    Else
        totalMass = oprd.ReferenceProduct.UserRefProperties.item("Mass").Value
    End If
    On Error GoTo 0
    Assmass = totalMass
End Function
' 优化计数逻辑：按需统计同级 PN
Private Function QtyinLV(ByVal oprd As Object) As Long
    On Error Resume Next
    If Not TypeOf oprd.Parent Is Products Then
        QtyinLV = 1: Exit Function
    End If
    Dim productsColl As Products: Set productsColl = oprd.Parent
    Dim targetPN As String: targetPN = oprd.ReferenceProduct.partNumber
    Dim i As Long, cnt As Long: cnt = 0
    For i = 1 To productsColl.count
        If productsColl.item(i).ReferenceProduct.partNumber = targetPN Then cnt = cnt + 1
    Next
    QtyinLV = cnt
    On Error GoTo 0
End Function
' 高效 BOM 生成 (主入口) - 返回 Typed Array
Public Function ProduceBOM(ByVal rootPrd As Object, Optional ByVal filterDuplicate As Boolean = True) As Bomline()
    ' Reset storage
    tempboms_count = 0
    ReDim tempboms(1 To CHUNK_SIZE)
    ' 内部递归执行
    TraverseProductTree rootPrd, 1, filterDuplicate
    If tempboms_count = 0 Then Exit Function
    ' Trim array to actual size and return
    Dim result() As Bomline
    ReDim result(1 To tempboms_count)
    Dim i As Long
    For i = 1 To tempboms_count
        result(i) = tempboms(i)
    Next
    ProduceBOM = result
End Function
' 递归辅助函数
Private Sub TraverseProductTree(ByVal oprd As Object, ByVal level As Long, ByVal filterDuplicate As Boolean)
    Dim bln As Bomline
    bln = getBomLine(oprd)
    bln.level = level
    ' Use Array instead of Collection
    pushBOM bln
    Dim children As Products: Set children = oprd.Products
    If children.count > 0 Then
        Dim dict As Object: Set dict = KCL.InitDic
        Dim i As Long
        For i = 1 To children.count
            Dim child As Object: Set child = children.item(i)
            If filterDuplicate Then
                If Not dict.Exists(child.ReferenceProduct.partNumber) Then ' Fixed: use ReferenceProduct
                    dict.Add child.ReferenceProduct.partNumber, 1
                    TraverseProductTree child, level + 1, filterDuplicate
                End If
            Else
                TraverseProductTree child, level + 1, filterDuplicate
            End If
        Next
    End If
End Sub

' 获取用于 RW_Revise 的强类型数据 (替代 attLv2Prd)
' 第一层子产品按 ReferenceProduct.partNumber 去重，并缓存 PN -> 实例集合 供写入联动
Public Function GetReviseItems(ByVal oprd As Object) As Bomline()
    tempboms_count = 0
    ReDim tempboms(1 To CHUNK_SIZE)
    Set m_RvPnMap = KCL.InitDic(vbBinaryCompare)
    TraverseTwoLevelsDedup oprd
    If tempboms_count = 0 Then Exit Function
    Dim result() As Bomline
    ReDim result(1 To tempboms_count)
    Dim i As Long
    For i = 1 To tempboms_count
        result(i) = tempboms(i)
    Next
    GetReviseItems = result
End Function
' RW_Revise 专用：第一层子产品按 PN 去重，同时缓存 PN -> 全部同 PN 实例集合
Private Sub TraverseTwoLevelsDedup(ByVal oprd As Object)
    pushBOM getBomLine(oprd)     ' 根产品（不参与去重）
    Dim children As Products: Set children = oprd.Products
    Dim i As Long
    For i = 1 To children.count
        Dim child As Object: Set child = children.item(i)
        Dim PN As String: PN = child.ReferenceProduct.partNumber
         Dim coll As Object
        If m_RvPnMap.Exists(PN) Then
            Set coll = m_RvPnMap(PN)
        Else
            Set coll = New Collection
            m_RvPnMap.Add PN, coll
        End If
        coll.Add child
       If coll.count = 1 Then pushBOM getBomLine(child)
    Next
End Sub

' 按原始 PN 查找第一层全部同 PN 子实例，并逐个写入属性（联动同步）
Public Sub modattByPN(ByVal originalPN As String, ByVal uInfo As Cls_PropInfo)
    If m_RvPnMap Is Nothing Then Exit Sub
    If Not m_RvPnMap.Exists(originalPN) Then Exit Sub
    Dim coll As Object: Set coll = m_RvPnMap(originalPN)
    ' 若为重复零件（数量 > 1），清空实例名，防止同级重名冲突
    If coll.count > 1 Then uInfo.Inst = ""
    Dim k As Long
    For k = 1 To coll.count
        Call modatt(coll(k), uInfo)
    Next k
End Sub

' 统一属性回写入口（接收 Cls_PropInfo，彻底告别数组下标判断）
Public Function modatt(ByVal oprd As Object, ByVal uInfo As Cls_PropInfo) As Boolean
    modatt = False
    Dim refPrd As Object: Set refPrd = oprd.ReferenceProduct
    Dim currAtt As Bomline: currAtt = getBomLine(oprd)
    Dim anyChanged As Boolean: anyChanged = False
    
    On Error Resume Next
    If uInfo.PN <> "" And uInfo.PN <> currAtt.partNumber Then
        Err.Clear: refPrd.partNumber = uInfo.PN
        If Err.Number = 0 Then anyChanged = True
    End If
    If uInfo.Nom <> "" And uInfo.Nom <> currAtt.Nomenclature Then
        Err.Clear: refPrd.Nomenclature = uInfo.Nom
        If Err.Number = 0 Then anyChanged = True
    End If
    If uInfo.Def <> "" And uInfo.Def <> currAtt.Definition Then
        Err.Clear: refPrd.Definition = uInfo.Def
        If Err.Number = 0 Then anyChanged = True
    End If
    If Trim$(uInfo.Inst) <> "" And Trim$(uInfo.Inst) <> currAtt.InstanceName Then
        Err.Clear: oprd.Name = Trim$(uInfo.Inst)
        If Err.Number = 0 Then anyChanged = True
    End If
    If uInfo.Mat <> "" And uInfo.Mat <> currAtt.material Then
        Err.Clear: refPrd.UserRefProperties.item("Material").Value = uInfo.Mat
        If Err.Number = 0 Then anyChanged = True
    End If
    If uInfo.Dens <> "" And val(uInfo.Dens) <> currAtt.Density Then
        Err.Clear: refPrd.Parent.part.Parameters.RootParameterSet.ParameterSets.item("Part_info").DirectParameters.item("Density").Value = val(uInfo.Dens)
        If Err.Number = 0 Then anyChanged = True
    End If
    If uInfo.Thk <> "" And val(uInfo.Thk) <> currAtt.thickness Then
        Err.Clear: refPrd.Parent.part.Parameters.RootParameterSet.ParameterSets.item("Part_info").DirectParameters.item("Thickness").Value = val(uInfo.Thk)
        If Err.Number = 0 Then anyChanged = True
    End If
    On Error GoTo 0
    
    modatt = anyChanged
End Function




Public Sub initPrd(ByVal oprd As Object)
    Dim refPrd As Object: Set refPrd = oprd.ReferenceProduct
    EnsureParamExists refPrd.UserRefProperties, "Mass", "Mass"
    Dim oPart As Object
    On Error Resume Next
    Set oPart = refPrd.Parent.part
    On Error GoTo 0
    If Not oPart Is Nothing Then
        iniPrt oprd
    Else ' 仅产品：发布属性
        EnsurePublication refPrd, "Mass", "Properties\Mass"
    End If
End Sub
Private Sub iniPrt(ByVal oprd As Object)
    Dim refPrd As Object: Set refPrd = oprd.ReferenceProduct
    Dim oPart As Object: Set oPart = refPrd.Parent.part
    ' 1. 用户自定义属性
    Dim names As Variant: names = Array("Mass", "Material", "Thickness", "Density")
    Dim types As Variant: types = Array("Mass", "String", "Length", "Density")
    Dim i As Long
    For i = 0 To 3: EnsureParamExists refPrd.UserRefProperties, names(i), types(i): Next
    ' 2. 参数集合 Part_info
    Dim infoSet As Object
    On Error Resume Next
    Set infoSet = oPart.Parameters.RootParameterSet.ParameterSets.item("Part_info")
    If infoSet Is Nothing Then Set infoSet = oPart.Parameters.RootParameterSet.ParameterSets.CreateSet("Part_info")
    On Error GoTo 0
    ' 3. 零件参数 (包含 iBodys 列表)
    Dim infoNames As Variant: infoNames = Array("sumVol", "Thickness", "Density", "Mass")
    Dim infoTypes As Variant: infoTypes = Array("Volume", "Length", "Density", "Mass")
    For i = 0 To 3: EnsureParamExists infoSet.DirectParameters, infoNames(i), infoTypes(i): Next
    ' 特别处理 iBodys 列表
    Dim iBodys As Object
    On Error Resume Next
        Set iBodys = infoSet.DirectParameters.item("iBodys")
        If iBodys Is Nothing Then Set iBodys = infoSet.DirectParameters.CreateList("iBodys")
        If Not oPart.MainBody Is Nothing Then  ' 将 MainBody 同步到 iBodys 列表
            Dim bodyInList As Boolean: bodyInList = False
            Dim j As Long
            For j = 1 To iBodys.ValueList.count
                If iBodys.ValueList.item(j).Name = oPart.MainBody.Name Then
                    bodyInList = True
                    Exit For
                End If
            Next
            If Not bodyInList Then iBodys.ValueList.Add oPart.MainBody
        End If
        Call nosamebdy_bdylst(oPart)
    On Error GoTo 0
    ' 4. 发布
    For i = 1 To 3: EnsurePublication refPrd, infoNames(i), "Parameters\Part_info\" & infoNames(i): Next
    ' 5. 公式与规则
    ApplyEngineeringLogic oPart, refPrd, infoSet
End Sub
Sub nosamebdy_bdylst(oprt)
    Dim lstPara, lstbdys, colls, odic, keeplst, currObj, objkey, itm, bdy
    Set lstPara = oprt.Parameters.RootParameterSet.ParameterSets.item("Part_info")
    Set lstbdys = lstPara.DirectParameters.item("iBodys")
  Set colls = lstbdys.ValueList
    Set odic = KCL.InitDic
    Set keeplst = KCL.InitDic
    For Each currObj In colls
        objkey = KCL.GetInternalName(currObj)
        If Not odic.Exists(objkey) Then
          odic(objkey) = 1
          keeplst(objkey) = 1
          End If
     Next
     For Each itm In colls
      colls.Remove itm.Name
        Next itm
    For Each bdy In oprt.bodies
           If keeplst.Exists(KCL.GetInternalName(bdy)) Then colls.Add bdy
    Next
End Sub
Private Sub EnsureParamExists(ByVal coll As Object, ByVal Name As String, ByVal pType As String)
    On Error Resume Next
    Dim p As Object: Set p = coll.item(Name)
    If p Is Nothing Then
        Select Case pType
            Case "String": coll.CreateString Name, ""
            Case "Mass", "Density", "Length", "Volume": coll.CreateDimension Name, pType, 0
        End Select
    End If
    On Error GoTo 0
End Sub
Private Sub EnsurePublication(ByVal refPrd As Object, ByVal pubName As String, ByVal refPath As String)
    On Error Resume Next
    Dim pubs As Object
    Dim oPub As Object:
    Set pubs = refPrd.Publications
    Set oPub = pubs.item(pubName)
    Dim isupdated As Boolean: isupdated = True
    If IsNothing(oPub) Then
        Set oPub = pubs.Add(pubName)
        isupdated = False
    Else
        Dim valObj As Object: Set valObj = Nothing
            Set valObj = oPub.Valuation
        If valObj Is Nothing Then
            isupdated = False
'            pubs.Remove (pubName)
'            Set oPub = pubs.Add(pubName)
        End If
    End If
    If isupdated = False Then
        Dim oref As Object: Set oref = refPrd.CreateReferenceFromName("." & "\" & refPath)
        pubs.SetDirect pubName, oref
        If Err.Number <> 0 Then
            Debug.Print "发布失败：" & pubName & " → SetDirect执行错误"
            Exit Sub
        End If
    End If
    refPrd.Update
        Set oPub = pubs.item(pubName)
        If oPub Is Nothing Or oPub.Valuation Is Nothing Then
            Debug.Print "发布失败：" & pubName & " → 发布估值无效"
            Exit Sub
        End If
    On Error GoTo 0
End Sub
Private Sub ApplyEngineeringLogic(ByVal oPart As Object, ByVal refPrd As Object, ByVal infoSet As Object)
    Dim rels As Object: Set rels = oPart.Relations
    On Error Resume Next
    ' 规则：体积计算
    Dim rule As Object: Set rule = rels.item("sum_all_Vol")
    EKL_STR = ekl1 & ekl2
    If rule Is Nothing Then
        Set rule = rels.CreateProgram("sum_all_Vol", "计算体积", EKL_STR)
    Else
         rule.Modify EKL_STR
    End If
    rule.Hidden = True
    ' 公式：质量计算
    CreateFormula rels, "cal_Mass", infoSet.DirectParameters.item("Mass"), "round(Part_info\sumVol * Part_info\Density, ""kg"", 4)"
    CreateFormula rels, "link_Mass", refPrd.UserRefProperties.item("Mass"), "Part_info\Mass"   ' 链接到 UserRefProperties
    CreateFormula rels, "link_Thickness", refPrd.UserRefProperties.item("Thickness"), "Part_info\Thickness"
    CreateFormula rels, "link_Density", refPrd.UserRefProperties.item("Density"), "Part_info\Density"
    On Error GoTo 0
End Sub
Private Sub CreateFormula(ByVal rels As Object, ByVal fName As String, ByVal targetPara As Object, ByVal F_value As String)
    Dim f As Object: Set f = Nothing
    On Error Resume Next
        Set f = rels.item(fName)
        If f Is Nothing Then
            Set f = rels.CreateFormula(fName, "", targetPara, F_value)
        Else
             If StrComp(f.Value, F_value, vbTextCompare) <> 0 Then f.Modify (F_value)
        End If
    f.Hidden = True
    On Error GoTo 0
End Sub
Public Sub DelQuery(ByVal iQuery As String, Optional ByVal iRange = Nothing)
    If mSelection Is Nothing Then Exit Sub
On Error Resume Next
  If iRange Is Nothing Then
    mSelection.Search iQuery & ",all"
  Else
     mSelection.Add iRange
     mSelection.Search iQuery & ",sel"
  End If
    If mSelection.Count2 <> 0 Then mSelection.Delete
    Error.Clear
On Error GoTo 0
End Sub

