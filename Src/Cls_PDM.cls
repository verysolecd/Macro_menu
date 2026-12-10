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
'公有变量
Public Event ProductChanged()
' 私有变量
Private mProduct As Object          ' 存储当前产品
Private mSelection As Object        ' 存储当前选择集
Private m_RvPnMap As Object
' 变量及辅助数组 (Updated for Array Storage)
Private tempboms() As Bomline       ' Dynamic array for Bomlines
Private tempboms_count As Long        ' Current count of items
Private Const CHUNK_SIZE As Long = 150 ' Array growth chunk size
' 变EKL的字符串
Private EKL_STR As String
Private Const ekl1 As String = "let lst(list) set lst=Part_info\iBodys let V (Volume) V=0 let i(integer) i=1"
Private Const ekl2 As String = " for i while i<=lst.Size() {V=V+smartVolume(lst.GetItem(i)) i=i+1} Part_info\sumVol =V"
Private Const mdlname As String = "Cls_PDM"

Private Sub Class_Initialize()
    On Error Resume Next
    Set g_allPN = KCL.InitDic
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

' ==============================================================================
' 属性访问器
' ==============================================================================
Public Property Get CurrentProduct() As Object
    Set CurrentProduct = mProduct
End Property

Public Property Set CurrentProduct(ByVal newProduct As Object)
    Set mProduct = newProduct
    RaiseEvent ProductChanged
End Property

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

' ==============================================================================
' BOM 读取与生成核心逻辑（单遍线性扫描 O(N) 提速版）
' ==============================================================================
Private Sub pushBOM(item As Bomline)
    tempboms_count = tempboms_count + 1
    If tempboms_count > UBound(tempboms) Then
        ReDim Preserve tempboms(1 To tempboms_count + CHUNK_SIZE)
    End If
    tempboms(tempboms_count) = item
End Sub

Public Function getBomLine(ByVal oprd As Object, Optional ByVal knownQty As Long = -1) As Bomline
    Dim item As Bomline
    Dim refPrd As Object: Set refPrd = oprd.ReferenceProduct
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
        .Quantity = IIf(knownQty > 0, knownQty, QtyinLV(oprd))
        .UID = refPrd.partNumber
    End With
    getBomLine = item
End Function

Public Function ProduceBOM(ByVal rootPrd As Object, Optional ByVal filterDuplicate As Boolean = True) As Bomline()
    tempboms_count = 0
    ReDim tempboms(1 To CHUNK_SIZE)
    Call TraverseAndCalcBOM(rootPrd, 1, filterDuplicate, 1)
    If tempboms_count = 0 Then Exit Function
    Dim result() As Bomline
    ReDim result(1 To tempboms_count)
    Dim i As Long
    For i = 1 To tempboms_count
        result(i) = tempboms(i)
    Next i
    ProduceBOM = result
End Function

Private Function TraverseAndCalcBOM(ByVal oprd As Object, ByVal level As Long, _
                                      ByVal filterDuplicate As Boolean, ByVal knownQty As Long) As Double
    Dim bln As Bomline
    bln = getBomLine(oprd, knownQty)
    bln.level = level
    pushBOM bln
    Dim curRowIdx As Long: curRowIdx = tempboms_count
    
    Dim children As Products: Set children = oprd.Products
    Dim childCount As Long: childCount = children.count
    If childCount = 0 Then
        TraverseAndCalcBOM = bln.mass
        Exit Function
    End If
    
    Dim dictQty As Object: Set dictQty = KCL.InitDic(vbBinaryCompare)
    Dim childArr() As Object, pnArr() As String
    ReDim childArr(1 To childCount)
    ReDim pnArr(1 To childCount)
    
    Dim i As Long, pn As String
    For i = 1 To childCount
        Set childArr(i) = children.item(i)
        pn = childArr(i).ReferenceProduct.partNumber
        pnArr(i) = pn
        If dictQty.Exists(pn) Then
            dictQty(pn) = dictQty(pn) + 1
        Else
            dictQty.Add pn, 1
        End If
    Next i
    
    Dim dictDone As Object: Set dictDone = KCL.InitDic(vbBinaryCompare)
    Dim totalMass As Double: totalMass = 0
    Dim subUnitMass As Double, qtyInCurLv As Long
    
    For i = 1 To childCount
        pn = pnArr(i)
        qtyInCurLv = dictQty(pn)
        If filterDuplicate Then
            If Not dictDone.Exists(pn) Then
                dictDone.Add pn, True
                subUnitMass = TraverseAndCalcBOM(childArr(i), level + 1, filterDuplicate, qtyInCurLv)
                totalMass = totalMass + subUnitMass * qtyInCurLv
            End If
        Else
            subUnitMass = TraverseAndCalcBOM(childArr(i), level + 1, filterDuplicate, qtyInCurLv)
            totalMass = totalMass + subUnitMass
        End If
    Next i
    
    On Error Resume Next
    oprd.ReferenceProduct.UserRefProperties.item("Mass").Value = totalMass
    On Error GoTo 0
    tempboms(curRowIdx).mass = totalMass
    
    TraverseAndCalcBOM = totalMass
End Function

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
    Next i
    GetReviseItems = result
End Function

Private Sub TraverseTwoLevelsDedup(ByVal oprd As Object)
    pushBOM getBomLine(oprd)
    Dim children As Products: Set children = oprd.Products
    Dim i As Long
    For i = 1 To children.count
        Dim child As Object: Set child = children.item(i)
        Dim pn As String: pn = child.ReferenceProduct.partNumber
        Dim coll As Object
        If m_RvPnMap.Exists(pn) Then
            Set coll = m_RvPnMap(pn)
        Else
            Set coll = New Collection
            m_RvPnMap.Add pn, coll
        End If
        coll.Add child
        If coll.count = 1 Then pushBOM getBomLine(child)
    Next i
End Sub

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
    Next i
    QtyinLV = cnt
    On Error GoTo 0
End Function

' ==============================================================================
' 双向同步与属性回写引擎（含统一实例名重排与错误细节捕获）
' ==============================================================================
Public Function SyncBomToCatia(ByVal rootPrd As Object, ByVal dictSyncMap As Object, _
                               ByVal xlWs As Object, ByVal anchorCol As Long, _
                               Optional ByVal syncInstName As Boolean = True) As String
    On Error GoTo SafeExit
    KCL.CatiaFreeze True
    rootPrd.ApplyWorkMode DESIGN_MODE
    
    Dim dictDone As Object: Set dictDone = KCL.InitDic(vbBinaryCompare)
    Dim okCnt As Long: okCnt = 0
    Dim errMsg As String: errMsg = ""
    
    ' 1. 同步顶层根节点本身
    Dim rootKey As String: rootKey = rootPrd.ReferenceProduct.partNumber
    If dictSyncMap.Exists(rootKey) Then
        Dim Arr_att2rv As Cls_PropInfo: Set Arr_att2rv = dictSyncMap(rootKey)
        Dim rNewPN As String: rNewPN = Trim$(Arr_att2rv.pn)
        dictDone.Add rootKey, True
        If modatt(rootPrd, Arr_att2rv, errMsg) Then
            okCnt = okCnt + 1
            If rNewPN <> "" And Not xlWs Is Nothing Then
                xlWs.Cells(Arr_att2rv.xlrow_rv, anchorCol).Value = rNewPN
            End If
        End If
    End If
    
    ' 2. 递归同步所有子节点
    TraverseAndApply rootPrd, dictSyncMap, dictDone, xlWs, anchorCol, syncInstName, okCnt, errMsg
    Call Assmass(rootPrd)
    On Error Resume Next: rootPrd.Update: On Error GoTo 0

SafeExit:
    KCL.CatiaFreeze False
    If okCnt = 0 And errMsg = "" Then
        Dim sampleExcelKey As String: sampleExcelKey = ""
        If dictSyncMap.count > 0 Then sampleExcelKey = dictSyncMap.keys()(0)
        SyncBomToCatia = "匹配到 0 个节点！" & vbCrLf & _
                         "CATIA根节点：[" & rootKey & "]" & vbCrLf & _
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
    
    Dim i As Long
    For i = 1 To children.count
        Dim child As Object: Set child = children.item(i)
        Dim refPrd As Object: Set refPrd = child.ReferenceProduct
        Dim curKey As String: curKey = refPrd.partNumber
        
        If dictSyncMap.Exists(curKey) Then
            Dim rowInfo As Cls_PropInfo: Set rowInfo = dictSyncMap(curKey)
            Dim newPN As String: newPN = Trim$(rowInfo.pn)
            
            ' A. 仅对该零件第一次出现时写入 ReferenceProduct 共有属性
            If Not dictDone.Exists(curKey) Then
                dictDone.Add curKey, True
                Dim origInst As String: origInst = rowInfo.inst
                If syncInstName Or QtyinLV(child) > 1 Then rowInfo.inst = ""
                If modatt(child, rowInfo, errMsg) Then
                    okCnt = okCnt + 1
                    If newPN <> "" And Not xlWs Is Nothing Then
                        xlWs.Cells(rowInfo.xlrow_rv, anchorCol).Value = newPN
                    End If
                End If
                rowInfo.inst = origInst
            End If
        End If
        
        If child.Products.count > 0 Then
            TraverseAndApply child, dictSyncMap, dictDone, xlWs, anchorCol, syncInstName, okCnt, errMsg
        End If
    Next i
    
    ' B. 勾选“回写时排序实例名”时，统一调用公共防重名重排引擎
    If syncInstName Then
        RenameChildrenInstByPN children, False, "", "", "0"
    End If
End Sub

Public Function modatt(ByVal oprd As Object, ByVal att2rv As Cls_PropInfo, Optional ByRef errDetail As String = "") As Boolean
    modatt = False
    Dim refPrd As Object: Set refPrd = oprd.ReferenceProduct
    Dim currAtt As Bomline: currAtt = getBomLine(oprd, 1)
    Dim anyChanged As Boolean: anyChanged = False
    Dim itemErr As String: itemErr = ""
    
    On Error Resume Next
    If att2rv.nom <> "" And att2rv.nom <> currAtt.Nomenclature Then
        Err.Clear: refPrd.Nomenclature = att2rv.nom
        If Err.Number = 0 Then anyChanged = True Else itemErr = itemErr & "英文名失败;"
    End If
    If att2rv.def <> "" And att2rv.def <> currAtt.Definition Then
        Err.Clear: refPrd.Definition = att2rv.def
        If Err.Number = 0 Then anyChanged = True Else itemErr = itemErr & "中文名失败;"
    End If
    If Trim$(att2rv.inst) <> "" And Trim$(att2rv.inst) <> currAtt.InstanceName Then
        Err.Clear: oprd.Name = Trim$(att2rv.inst)
        If Err.Number = 0 Then anyChanged = True Else itemErr = itemErr & "实例名失败;"
    End If
    If att2rv.mat <> "" And att2rv.mat <> currAtt.material Then
        Err.Clear: refPrd.UserRefProperties.item("Material").Value = att2rv.mat
        If Err.Number = 0 Then anyChanged = True Else itemErr = itemErr & "材料属性缺失或只读;"
    End If
    If att2rv.dens <> "" And val(att2rv.dens) <> currAtt.Density Then
        Err.Clear: refPrd.Parent.part.Parameters.RootParameterSet.ParameterSets.item("Part_info").DirectParameters.item("Density").Value = val(att2rv.dens)
        If Err.Number = 0 Then anyChanged = True Else itemErr = itemErr & "密度参数缺失或只读;"
    End If
    If att2rv.thk <> "" And val(att2rv.thk) <> currAtt.thickness Then
        Err.Clear: refPrd.Parent.part.Parameters.RootParameterSet.ParameterSets.item("Part_info").DirectParameters.item("Thickness").Value = val(att2rv.thk)
        If Err.Number = 0 Then anyChanged = True Else itemErr = itemErr & "厚度参数缺失或只读;"
    End If
    ' 最后一步再修改 PartNumber，防止提前刷新句柄影响后续属性写入
    If att2rv.pn <> "" And att2rv.pn <> currAtt.partNumber Then
        Err.Clear: refPrd.partNumber = att2rv.pn
        If Err.Number = 0 Then anyChanged = True Else itemErr = itemErr & "零件号修改失败;"
    End If
    On Error GoTo 0
    
    If itemErr <> "" Then
        errDetail = errDetail & "[" & currAtt.partNumber & "]: " & itemErr & vbCrLf
    End If
    modatt = anyChanged
End Function

' ==============================================================================
' 统一实例名重排公共引擎（供 BOM 回写与 ASM_NomOrder 共同调用）
' ==============================================================================
Public Function RenameInstByPN_Level(ByVal oprd As Object, Optional ByVal mName As String = "", Optional ByVal numFmt As String = "00") As Long
    RenameInstByPN_Level = 0
    If oprd Is Nothing Then Exit Function
    If TypeOf oprd.Parent Is Products Then
        RenameInstByPN_Level = RenameChildrenInstByPN(oprd.Parent, False, oprd.ReferenceProduct.partNumber, mName, numFmt)
    Else
        Dim children As Object
        On Error Resume Next
        Set children = oprd.Products
        On Error GoTo 0
        If children Is Nothing Then Exit Function
        RenameInstByPN_Level = RenameChildrenInstByPN(children, False, "", mName, numFmt)
    End If
End Function

Public Function RenameInstByPN_Tree(ByVal m_Prd As Object, ByVal targetPN As String, Optional ByVal mName As String = "", Optional ByVal numFmt As String = "00") As Long
    RenameInstByPN_Tree = 0
    If m_Prd Is Nothing Or targetPN = "" Then Exit Function
    Dim children As Products
    On Error Resume Next
    Set children = m_Prd.Products
    On Error GoTo 0
    If children Is Nothing Then Exit Function
    If children.count < 1 Then Exit Function
    
    RenameInstByPN_Tree = RenameChildrenInstByPN(children, False, targetPN, mName, numFmt)
    Dim i As Long
    For i = 1 To children.count
        RenameInstByPN_Tree = RenameInstByPN_Tree + RenameInstByPN_Tree(children.item(i), targetPN, mName, numFmt)
    Next i
End Function

Public Function RenameChildrenInstByPN(ByVal children As Object, _
                                       ByVal onlyDup As Boolean, _
                                       ByVal filterPN As String, _
                                       ByVal mName As String, _
                                       Optional ByVal numFmt As String = "00") As Long
    RenameChildrenInstByPN = 0
    If children Is Nothing Then Exit Function
    Dim n As Long: n = children.count
    If n < 1 Then Exit Function
    
    Dim sibs() As Object: ReDim sibs(1 To n)
    Dim i As Long
    On Error Resume Next
    For i = 1 To n
        Set sibs(i) = children.item(i)
        If sibs(i) Is Nothing Then
            RenameChildrenInstByPN = 0
            Err.Clear
            Exit Function
        End If
    Next i
    On Error GoTo 0
    
    Dim groups As Object: Set groups = KCL.InitDic
    Dim pn As String
    For i = 1 To n
        pn = sibs(i).ReferenceProduct.partNumber
        If Not groups.Exists(pn) Then groups.Add pn, KCL.Initlst
        groups(pn).Add i
    Next i
    
    Dim used As Object: Set used = KCL.InitDic
    For i = 1 To n
        If Not used.Exists(sibs(i).Name) Then used.Add sibs(i).Name, True
    Next i
    
    Dim cnt As Long: cnt = 0
    Dim gkey As Variant, lst As Object, j As Long, base As String
    For Each gkey In groups.keys
        If filterPN <> "" And gkey <> filterPN Then GoTo NextGroup
        Set lst = groups(gkey)
        If onlyDup And lst.count < 2 Then GoTo NextGroup

        For j = 0 To lst.count - 1
            If used.Exists(sibs(lst(j)).Name) Then used.Remove sibs(lst(j)).Name
        Next j
        
        If mName <> "" Then
            base = mName
        Else
            base = Trim$(sibs(lst(0)).ReferenceProduct.Nomenclature)
            If base = "" Then base = Trim$(sibs(lst(0)).ReferenceProduct.partNumber)
        End If
        
        Dim k As Long, cand As String
        k = 0
        For j = 0 To lst.count - 1
            k = k + 1
            cand = NextUniqueInstName(base, k, used, numFmt)
            On Error Resume Next
            sibs(lst(j)).Name = cand
            If Err.Number = 0 Then
                If Not used.Exists(cand) Then used.Add cand, True
                cnt = cnt + 1
            Else
                Err.Clear
            End If
            On Error GoTo 0
        Next j
NextGroup:
    Next gkey

    RenameChildrenInstByPN = cnt
End Function

Private Function NextUniqueInstName(ByVal base As String, ByVal startK As Long, ByVal used As Object, ByVal numFmt As String) As String
    Dim k As Long: k = startK
    Dim cand As String
    Do
        cand = base & "." & Format$(k, numFmt)
        If Not used.Exists(cand) Then Exit Do
        k = k + 1
    Loop
    NextUniqueInstName = cand
End Function

' ==============================================================================
' 优化版质量计算（同级去重乘法提速）与模板初始化逻辑
' ==============================================================================
Public Function Assmass(ByVal oprd As Object) As Double
    Dim children As Products: Set children = oprd.Products
    Dim childCount As Long: childCount = children.count
    Dim totalMass As Double: totalMass = 0
    
    On Error Resume Next
    If childCount = 0 Then
        totalMass = val(oprd.ReferenceProduct.UserRefProperties.item("Mass").Value)
        Assmass = totalMass
        Exit Function
    End If
    
    Dim dictQty As Object: Set dictQty = KCL.InitDic(vbBinaryCompare)
    Dim childArr() As Object, pnArr() As String
    ReDim childArr(1 To childCount): ReDim pnArr(1 To childCount)
    Dim i As Long, pn As String
    
    For i = 1 To childCount
        Set childArr(i) = children.item(i)
        pn = childArr(i).ReferenceProduct.partNumber
        pnArr(i) = pn
        If dictQty.Exists(pn) Then dictQty(pn) = dictQty(pn) + 1 Else dictQty.Add pn, 1
    Next i
    
    Dim dictDone As Object: Set dictDone = KCL.InitDic(vbBinaryCompare)
    Dim subMass As Double
    For i = 1 To childCount
        pn = pnArr(i)
        If Not dictDone.Exists(pn) Then
            dictDone.Add pn, True
            subMass = Assmass(childArr(i))
            totalMass = totalMass + subMass * dictQty(pn)
        End If
    Next i
    
    oprd.ReferenceProduct.UserRefProperties.item("Mass").Value = totalMass
    On Error GoTo 0
    Assmass = totalMass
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
    Else
        EnsurePublication refPrd, "Mass", "Properties\Mass"
    End If
End Sub

Private Sub iniPrt(ByVal oprd As Object)
    Dim refPrd As Object: Set refPrd = oprd.ReferenceProduct
    Dim oPart As Object: Set oPart = refPrd.Parent.part
    Dim names As Variant: names = Array("Mass", "Material", "Thickness", "Density")
    Dim types As Variant: types = Array("Mass", "String", "Length", "Density")
    Dim i As Long
    For i = 0 To 3: EnsureParamExists refPrd.UserRefProperties, names(i), types(i): Next
    
    Dim infoSet As Object
    On Error Resume Next
    Set infoSet = oPart.Parameters.RootParameterSet.ParameterSets.item("Part_info")
    If infoSet Is Nothing Then Set infoSet = oPart.Parameters.RootParameterSet.ParameterSets.CreateSet("Part_info")
    On Error GoTo 0
    
    Dim infoNames As Variant: infoNames = Array("sumVol", "Thickness", "Density", "Mass")
    Dim infoTypes As Variant: infoTypes = Array("Volume", "Length", "Density", "Mass")
    For i = 0 To 3: EnsureParamExists infoSet.DirectParameters, infoNames(i), infoTypes(i): Next
    
    Dim iBodys As Object
    On Error Resume Next
    Set iBodys = infoSet.DirectParameters.item("iBodys")
    If iBodys Is Nothing Then Set iBodys = infoSet.DirectParameters.CreateList("iBodys")
    If Not oPart.MainBody Is Nothing Then
        Dim bodyInList As Boolean: bodyInList = False
        Dim j As Long
        For j = 1 To iBodys.ValueList.count
            If iBodys.ValueList.item(j).Name = oPart.MainBody.Name Then
                bodyInList = True
                Exit For
            End If
        Next j
        If Not bodyInList Then iBodys.ValueList.Add oPart.MainBody
    End If
    Call nosamebdy_bdylst(oPart)
    On Error GoTo 0
    
    For i = 1 To 3: EnsurePublication refPrd, infoNames(i), "Parameters\Part_info\" & infoNames(i): Next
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
    Dim pubs As Object: Set pubs = refPrd.Publications
    Dim oPub As Object: Set oPub = pubs.item(pubName)
    Dim isupdated As Boolean: isupdated = True
    If IsNothing(oPub) Then
        Set oPub = pubs.Add(pubName)
        isupdated = False
    Else
        Dim valObj As Object: Set valObj = Nothing
        Set valObj = oPub.Valuation
        If valObj Is Nothing Then isupdated = False
    End If
    If isupdated = False Then
        Dim oref As Object: Set oref = refPrd.CreateReferenceFromName("." & "\" & refPath)
        pubs.SetDirect pubName, oref
        If Err.Number <> 0 Then Exit Sub
    End If
    refPrd.Update
    On Error GoTo 0
End Sub

Private Sub ApplyEngineeringLogic(ByVal oPart As Object, ByVal refPrd As Object, ByVal infoSet As Object)
    Dim rels As Object: Set rels = oPart.Relations
    On Error Resume Next
    Dim rule As Object: Set rule = rels.item("sum_all_Vol")
    EKL_STR = ekl1 & ekl2
    If rule Is Nothing Then
        Set rule = rels.CreateProgram("sum_all_Vol", "计算体积", EKL_STR)
    Else
        rule.Modify EKL_STR
    End If
    rule.Hidden = True
    CreateFormula rels, "cal_Mass", infoSet.DirectParameters.item("Mass"), "round(Part_info\sumVol * Part_info\Density, ""kg"", 4)"
    CreateFormula rels, "link_Mass", refPrd.UserRefProperties.item("Mass"), "Part_info\Mass"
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
    Err.Clear
    On Error GoTo 0
End Sub


