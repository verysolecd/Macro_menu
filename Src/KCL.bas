Option Explicit
Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
#If VBA7 Then
    Private Declare PtrSafe Function timeGetTime Lib "winmm.dll" () As Long
    Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal nCmdShow As Long) As Long
#Else
    Private Declare Function timeGetTime Lib "winmm.dll" () As Long
    Private Declare Function SetForegroundWindow Lib "user32" (ByVal hwnd As Long) As Long
    Private Declare Function ShowWindow Lib "user32" (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long
#End If





Public Type Bomline
    level           As Integer        ' 层级
    partNumber      As String    ' 件号
    Nomenclature    As String  ' 英文名称
    Definition      As String    ' 中文名称
    InstanceName    As String  ' 实例名
    Quantity        As Long        ' 数量
    mass            As Double          ' 单重
    material        As String      ' 材质
    thickness       As Double     ' 厚度
    Density         As Double       ' 密度
    UID       As String
    UserProp2       As String
End Type

Public Type p2col_map
    pn As Long
    nom As Long
    def As Long
    inst As Long
    mat As Long
    dens As Long
    thk As Long
    UID As Long
End Type

Public MapBOM As p2col_map
Public MapGX As p2col_map
Public MapRV As p2col_map

Public Type ParamItem
    Name            As String
    ParamType       As String
    Value           As Variant
    target          As Object    ' 指向 CATIA Parameter 对象
    Description     As String
End Type


Public rootDoc
Public rootPrd  As Object
Public xlApp As Object
Public gwb As Object
Public gws  As Object
Public PDM As Cls_PDM
Public XLM As Cls_XLM
Public g_allPN As Object
Public g_Picpath
Public g_Btn


' 常量定义
Private Const SW_MAXIMIZE = 3
Private Const SW_NORMAL = 1
Private mSW& ' 秒表开始时间
Private m_Fso As Object
Private m_RegEx As Object



'*****计时相关函数*****
' 启动秒表
Private Const mdlname As String = "KCL"
Sub SW_Start()
    mSW = timeGetTime
End Sub
' 获取计时时间
''' @return:Double(Unit:s)
Function SW_GetTime#()
    SW_GetTime = IIf(mSW = 0, -1, (timeGetTime - mSW) * 0.001)
End Function
'*****CATIA相关函数*****=================================================
' 循环选择项目
Sub LoopSel()
    Dim msg$: msg = "请选择项目 : 按ESC键退出"
    Dim SI As AnyObject
    Dim doc As Document: Set doc = CATIA.ActiveDocument
    Do
        Set SI = SelectItem(msg)
        If IsNothing(SI) Then Exit Do
        Stop
    Loop
End Sub
' 检查是否可以执行操作
''' @param:DocTypes-array(string),string 指定可执行操作的文档类型
''' @return:Boolean
Function CanExecute(ByVal docTypes As Variant) As Boolean
    CanExecute = False
    If CATIA.Windows.count < 1 Then: MsgBox "没有打开的窗口": Exit Function
    If VarType(docTypes) = vbString Then
      docTypes = VBA.LCase(docTypes)
        docTypes = Split(docTypes, ",") '过滤器转数组
    End If
    If Not checkFilterType(docTypes) Then Exit Function '过滤器检查，非数组则退出
    
   Dim errMsg As String: errMsg = "不支持当前文档类型。" + vbNewLine + "(仅支持" + Join(docTypes, ",") + ")"
    CanExecute = checkDocType(docTypes)
    If Not CanExecute Then MsgBox errMsg, vbExclamation + vbOKOnly
End Function
' 检查文档类型
''' @param:DocTypes-指定的文档类型
Function checkDocType(ByVal docTypes As Variant)
    If CATIA.Windows.count < 1 Then: MsgBox "没有打开的窗口": Exit Function
    checkDocType = False
    If VarType(docTypes) = vbString Then
         docTypes = VBA.LCase(docTypes)
        docTypes = VBA.Split(docTypes, ",") '过滤器转数组
    End If
    If Not checkFilterType(docTypes) Then Exit Function '过滤器检查，非数组则退出
    
    Dim ActDoc As Document
        On Error Resume Next
            Set ActDoc = CATIA.ActiveDocument
        On Error GoTo 0
    If ActDoc Is Nothing Then: Exit Function
     If UBound(filter(docTypes, VBA.LCase(TypeName(ActDoc)))) < 0 Then '此处filter函数是VBA中比较后返回数组的函数
        Exit Function
    End If
    checkDocType = True
End Function

'按信息和filter选择产品
Function selPrd(ByVal msg$, _
                    Optional ByVal filter As Variant = Empty)
                    
    If checkDocType("partdocument") Then
        Set selPrd = CATIA.ActiveDocument.Product
        Exit Function
    End If
    Dim se As SelectedElement
    Set se = SelectElement(msg, filter)
    If IsNothing(se) Then
        Set selPrd = se
    Else
        Set selPrd = se.LeafProduct
    End If
End Function

' === 通用零件选择器：支持点击 3D 几何元素、结构树 Product 实例或 Part 本体 ===
Public Function selPart(Optional ByVal msg As String = "请选择目标零件（支持点击几何元素或结构树节点）") As part
    Set selPart = Nothing
    If Not CanExecute("ProductDocument,PartDocument") Then Exit Function

    ' 1. 若当前本身就是单零件文档，直接返回其 Part
    If checkDocType("partdocument") Then
        Set selPart = CATIA.ActiveDocument.part
        Exit Function
    End If

    Dim oDoc As Document: Set oDoc = CATIA.ActiveDocument
    Dim sel As Object: Set sel = oDoc.Selection
    Dim targetPart As part

    ' 2. 优先检查预选区（支持“先选后点”操作习惯）
    If sel.count = 1 Then
        Set targetPart = ResolvePartFromSelElem(sel.item(1))
        If Not targetPart Is Nothing Then
            sel.Clear
            Set selPart = targetPart
            Exit Function
        End If
    End If

    ' 3. 交互点选：过滤器同时开放 Product 实例、Part 本体与所有几何元素（AnyObject）
    Dim filter(0) As Variant: filter(0) = "AnyObject"
    Dim se As Object
    Do
        sel.Clear
        Select Case sel.SelectElement2(filter, msg, False)
            Case "Cancel", "Undo", "Redo"
                sel.Clear
                Exit Function
        End Select

        Set se = sel.item(1)
        Set targetPart = ResolvePartFromSelElem(se)
        sel.Clear

        If Not targetPart Is Nothing Then
            Set selPart = targetPart
            Exit Function
        Else
            MsgBox "所选对象不是有效的单个零件（请勿选择子装配体），请重新选择！", vbExclamation, "选择提示"
        End If
    Loop
End Function

' --- 内部解析器：从任意 SelectedElement 提取底层 Part 对象 ---
Private Function ResolvePartFromSelElem(ByVal se As SelectedElement) As part
    Set ResolvePartFromSelElem = Nothing
    If se Is Nothing Then Exit Function

    On Error Resume Next
    ' 路径 A：装配体环境下的核心捷径（无论是点击几何体、Part 还是 Product 实例，LeafProduct 均指向所属实例）
    Dim leafPrd As Product
    Set leafPrd = se.LeafProduct
    If Not leafPrd Is Nothing Then
        ' 排除子装配体（子装配体 Products.count > 0，且其 ReferenceProduct.Parent 是 ProductDocument）
        If leafPrd.Products.count = 0 Then
            Dim refDoc As Object
            Set refDoc = leafPrd.ReferenceProduct.Parent
            If TypeName(refDoc) = "PartDocument" Then
                Set ResolvePartFromSelElem = refDoc.part
                Err.Clear
                On Error GoTo 0
                Exit Function
            End If
        End If
    End If

    ' 路径 B：兜底向上追溯父级树（兼容特殊上下文）
    Dim valObj As AnyObject: Set valObj = se.Value
    If TypeName(valObj) = "Part" Then
        Set ResolvePartFromSelElem = valObj
    Else
        Set ResolvePartFromSelElem = GetParent_Of_T(valObj, "Part")
    End If
    Err.Clear
    On Error GoTo 0
End Function



'SelectItem vs SelectElement 区别
'两者都基于 SelectElement2 选择，区别在于返回值：
'
'SelectElement2  →  sel.Item(1)  →  SelectedElement 对象
'                                        │
'                    ┌───────────────────┼───────────────────┐
'                    │                   │                   │
'                  .Value              .Reference          .Type
'                 (原始对象)          (引用对象)          (类型字符串)
'                    │ │
'              SelectItem 返回这个   SelectElement 返回整个 SelectedElement
'SelectItem SelectElement
'返回类型    原始对象（.Value）  SelectedElement 整体
'返回内容举例    HybridShape、Face、Pad 等   包含 .Value、.Reference、.Type 等属性
'能拿到 Reference    ? 已经解包，丢失了  ? 通过 .Reference 获取
'适用场景    只需要操作对象本身（读属性、改名等）    需要将选择结果传给工厂方法（AddNewExtract、AddNewProject 等需要 Reference 的场景）
'处理 BRep Face  ? 拿到裸 Face 对象，无法转 Reference    ? .Reference 自带 GenericNaming，直接可用
'简单记忆
'SelectItem：拿东西本身 → "这个对象是什么，叫什么名字"
'SelectElement：拿选择凭证 → "我选了什么，在哪里，怎么引用它"' 选择项目 /产品/零件/body/几何图形集等


''' @param:Msg-提示信息
''' @param:Filter-array(string),string 选择过滤器(默认为AnyObject)
''' @return:AnyObject
Function SelectItem(ByVal msg$, _
                    Optional ByVal filter As Variant = Empty)
    Dim se As SelectedElement
    Set se = SelectElement(msg, filter)
    If IsNothing(se) Then
        Set SelectItem = se
    Else
        Set SelectItem = se.Value
    End If
End Function
' 选择元素
''' @param:Msg-提示信息
''' @param:Filter-array(string),string 选择过滤器(默认为AnyObject)
''' @return:SelectedElement
Function SelectElement(ByVal msg$, _
                           Optional ByVal filter As Variant = Empty)
    If IsEmpty(filter) Then filter = Array("AnyObject")
    If VarType(filter) = vbString Then filter = strToAry(filter)
    If Not checkFilterType(filter) Then Exit Function
    Dim sel: Set sel = CATIA.ActiveDocument.Selection: sel.Clear
    Select Case sel.SelectElement2(filter, msg, False)
        Case "Cancel", "Undo", "Redo"
             Set SelectElement = Nothing
            Exit Function
    End Select
    Set SelectElement = sel.item(1)
    sel.Clear
End Function
Function Selectmulti(ByVal msg$, _
                           Optional ByVal filter As Variant = Empty) ' _
                           As SelectedElement
    If IsEmpty(filter) Then filter = Array("AnyObject")
    If VarType(filter) = vbString Then filter = strToAry(filter)
    If Not checkFilterType(filter) Then Exit Function
    Dim sel: Set sel = CATIA.ActiveDocument.Selection: sel.Clear
    Select Case sel.SelectElement3(filter, msg, True, 2, True)
        Case "Cancel", "Undo", "Redo"
             Set Selectmulti = Nothing
            Exit Function
    End Select
    Set Selectmulti = sel
End Function
Public Function defPrd()
    Dim res As Integer
    Dim tmp
    Set tmp = Nothing
    res = MsgBox("“是”选择，“否”根节点，“取消”退出", vbYesNoCancel + vbDefaultButton2, "选择产品")
    Select Case res
        Case 6: Set tmp = KCL.selPrd("请选择目标产品")
        Case 7: Set tmp = CATIA.ActiveDocument.Product
        Case Else: Set tmp = Nothing
    End Select
    Set defPrd = tmp
End Function
' 获取内部名称
''' @param:AOj-AnyObject
''' @return:String
Function GetInternalName$(aoj)
    If IsNothing(aoj) Then
        GetInternalName = Empty: Exit Function
    End If
    GetInternalName = aoj.GetItem("ModelElement").internalName
End Function
' 获取obj的特定类型的父对象
''' @param:anyObj-AnyObject
''' @param:T-String
''' @return:AnyObject
Function GetParent_Of_T( _
                        ByVal anyObj As AnyObject, _
                        ByVal t As String) As AnyObject
    Dim anyObjName, parentName As String
    On Error Resume Next
        Set anyObj = asDisp(anyObj)
        anyObjName = anyObj.Name
        parentName = anyObj.Parent.Name
    On Error GoTo 0
    If TypeName(anyObj) = TypeName(anyObj.Parent) And _
       anyObjName = parentName Then
        Set GetParent_Of_T = Nothing
        Exit Function
    End If
    If TypeName(anyObj) = t Then
        Set GetParent_Of_T = anyObj
    Else
        Set GetParent_Of_T = GetParent_Of_T(anyObj.Parent, t)
    End If
End Function
Private Function asDisp(o As INFITF.CATBaseDispatch) As INFITF.CATBaseDispatch
    Set asDisp = o
End Function
Public Function get_aPartDoc()
    Set get_aPartDoc = Nothing
    Dim oprt, doc
    For Each doc In CATIA.Documents
        If TypeName(doc) = "PartDocument" Then
            Set get_aPartDoc = doc
            Exit Function
            End If
    Next
End Function
Public Function get_workPartDoc()  'in Assembly
    Set get_workPartDoc = Nothing
    Dim oDoc: Set oDoc = CATIA.ActiveDocument
    Dim sDocType As String: sDocType = LCase(TypeName(oDoc))
    If sDocType = "partdocument" Then
        Set get_workPartDoc = oDoc
        Exit Function
    ElseIf sDocType <> "productdocument" Then
        Exit Function
    End If
    Dim msel: Set msel = oDoc.Selection
    Dim bRestore As Boolean: bRestore = False
    Dim cachedSel() As Variant
    Dim i As Integer
    If msel.count > 0 Then
        bRestore = True
        ReDim cachedSel(msel.count - 1)
        For i = 1 To msel.count
           Set cachedSel(i - 1) = msel.item(i).Value
        Next
    End If
    msel.Clear
    msel.Search "CATprtSearch.PartFeature,in" '"CATprtSearch.PartFeature,in"
    Dim itemp
    Set itemp = Nothing
    On Error Resume Next
        If msel.count > 0 Then Set itemp = msel.item(1).LeafProduct.ReferenceProduct.Parent '.part
        Err.Clear
    On Error GoTo 0
    msel.Clear
    If bRestore Then
        On Error Resume Next
        For i = 0 To UBound(cachedSel)
            If Not cachedSel(i) Is Nothing Then
                msel.Add cachedSel(i)
            End If
        Next
        On Error GoTo 0
    End If
    Set get_workPartDoc = itemp
End Function
'==========================
'Option Explicit
'  existWkPrt(m_Doc,m_workPrtDoc,m_prt,msel)
'    Private m_Doc         As Document       ' 当前激活文档
'    Private m_workPrtDoc   As PartDocument   ' 当前激活的零件文档
'    Private m_prt         As part           ' 当前激活的Part对象
'    Private m_Sel         As Selection      ' 选择集对象

Public Function existWkPrt(m_Doc, m_workPrtDoc, m_prt, m_Sel) As Boolean
    If Not CanExecute("Productdocument,PartDocument") Then
        existWkPrt = False: Exit Function
    End If
    On Error Resume Next
    Set m_Doc = CATIA.ActiveDocument
    Set m_workPrtDoc = KCL.get_workPartDoc
    Set m_prt = m_workPrtDoc.part
    Set m_Sel = m_Doc.Selection
    Err.Clear: On Error GoTo 0
    If IsNothing(m_prt) Then
        MsgBox "未检测到激活的零件文档，请先双击激活一个零件！", vbExclamation
        existWkPrt = False
    Else
        existWkPrt = True
    End If
End Function


'Public Function CurPart() As part
'    Dim oDoc As Document
'    Set oDoc = CATIA.ActiveDocument
'    Set CurPart = Nothing
'
'    If TypeName(oDoc) = "PartDocument" Then
'        Set CurPart = oDoc.part
'    ElseIf TypeName(oDoc) = "ProductDocument" Then
'        On Error Resume Next
'        Dim oActObj
'        Set oActObj = CATIA.ActiveDocument.Selection.ActiveObject
'        If TypeName(oActObj) = "Part" Then
'            Set CurPart = oActObj
'        Else
'            Set CurPart = CATIA.ActiveDocument.Selection.FindObject("CATIAPart")
'        End If
'        On Error GoTo 0
'        If CurPart Is Nothing Then
'            MsgBox "请确保已双击激活（蓝条）一个零件。"
'            Exit Function
'        End If
'    End If
'End Function
Public Sub toMP()
    On Error Resume Next
    Dim shell As Object
    Set shell = CreateObject("WScript.Shell")
    shell.Run "https://mp.weixin.qq.com/s?__biz=MzU5MTk1MDUwNg==&mid=2247484525&idx=1&sn=554a37aff4bc876424043a9aa5968d6d&scene=21&poc_token=HCUyg2ijuHYXMx810A5yID4tAYIemJFdJ7FpVvew"
    Set shell = Nothing
    If Err.Number <> 0 Then
        MsgBox "无法公众号链接" & vbCrLf & "错误: " & Err.Description, vbExclamation, "链接错误"
    End If
    On Error GoTo 0
End Sub
'========================数组处理==========================================================================
' 获取数组指定范围的元素
''' @param:Ary-Variant(Of Array)
''' @param:StartIdx-Long
''' @param:EndIdx-Long
''' @return:Variant(Of Array)
Function GetRangeAry(ByVal ary As Variant, ByVal startIdx&, ByVal endIdx&) As Variant
    If Not IsArray(ary) Then Exit Function
    If endIdx - startIdx < 0 Then Exit Function
    If startIdx < 0 Then Exit Function
    If endIdx > UBound(ary) Then Exit Function
    Dim rngAry() As Variant: ReDim rngAry(endIdx - startIdx)
    Dim i&
    For i = startIdx To endIdx
        rngAry(i - startIdx) = ary(i)
    Next
    GetRangeAry = rngAry
End Function
' 检查是否为字符串数组
Private Function IsStringAry(ByVal ary As Variant) As Boolean
    IsStringAry = False
    If Not IsArray(ary) Then Exit Function
    Dim i&
    For i = 0 To UBound(ary)
        If Not VarType(ary(i)) = vbString Then Exit Function
    Next
    IsStringAry = True
End Function
' 将字符串转换为数组变量
Private Function strToAry(ByVal s$) As Variant
    Dim ary As Variant: ary = Split(s, ",")
    Dim oAry() As Variant: ReDim oAry(UBound(ary))
    Dim i&
    For i = 0 To UBound(ary)
        oAry(i) = ary(i)
    Next
    strToAry = oAry
End Function
' 检查过滤器类型是否有效（是字符串数组）
Private Function checkFilterType(ByVal ary As Variant) As Boolean
    checkFilterType = False
    Dim errMsg$: errMsg = "过滤器类型无效" + vbNewLine + _
                          "需要为Variant(String)类型的数组" + vbNewLine + _
                          "(具体请参考文档)"
    If Not IsStringAry(ary) Then
        MsgBox errMsg
        Exit Function
    End If
    checkFilterType = True
End Function
'=========================================通用函数========================================
' 检查对象是否为Nothing
''' @param:OJ-Variant(Of Object)
''' @return:Boolean
Function IsNothing(ByVal oj As Variant) As Boolean
    IsNothing = oj Is Nothing
End Function
' 检查对象是否为指定类型
''' @param:OJ-Object
''' @param:T-String
''' @return:Boolean
Function IsObj_T(ByVal oj As Object, ByVal t$) As Boolean
    IsObj_T = IIf(TypeName(oj) = t, True, False)
'    MsgBox TypeName(oj)
End Function
Public Function getItm(iname, colls)
 Dim itm ' 正确声明数组
    Set itm = Nothing
    On Error Resume Next
        Set itm = colls.item(iname)
            Err.Clear
            Err.Number = 0
    On Error GoTo 0
   Set getItm = itm
    Set itm = Nothing
End Function
Public Function SelectQuery(iQuery, Optional ByVal iRange = Nothing)
    Set SelectQuery = Nothing
    Dim msel As Selection
    Set msel = CATIA.ActiveDocument.Selection
    msel.Clear
    If VarType(iQuery) = vbString Then
'        iQuery = LCase(iQuery)
        iQuery = Split(iQuery, ",")
    End If
    If Not checkFilterType(iQuery) Then Exit Function
    Dim col As Collection
    Set col = New Collection
    Dim i, j As Long, Qry As String
    Dim obj As Object
    For i = LBound(iQuery) To UBound(iQuery)
        Qry = Trim(iQuery(i))
        If Qry = "" Then GoTo NextQry
        msel.Clear
        If iRange Is Nothing Then
            msel.Search Qry & ",all"
        Else
            msel.Add iRange
            msel.Search Qry & ",sel"
        End If
            For j = 1 To msel.Count2
                ' Set obj = msel.Item2(j).Value
                Set obj = msel.item(j).Value
                col.Add obj
            Next
NextQry:
    Next i
    msel.Clear
    For Each obj In col
        msel.Add obj
    Next
    Set SelectQuery = msel
End Function

Public Function getSearch(ByRef ifilter As Variant, ByRef iDoc)
    Set getSearch = Nothing
    On Error Resume Next
             Dim osel As Selection, i
             Set osel = iDoc.Selection
              osel.Clear
    If LCase(TypeName(ifilter)) = "string" Then
        With osel
            .Clear
            .Search (ifilter)
            .VisProperties.SetShow 1
        End With
    End If
        Set getSearch = osel
End Function

''' @param:Ary1-Variant(Of Array)
''' @param:Ary2-Variant(Of Array)
''' @return:Variant(Of Array)
Function JoinAry(ByVal ary1 As Variant, ByVal Ary2 As Variant)
    Select Case True
        Case Not IsArray(ary1) And Not IsArray(Ary2)
            JoinAry = Empty: Exit Function
        Case Not IsArray(ary1)
            JoinAry = Ary2: Exit Function
        Case Not IsArray(Ary2)
            JoinAry = ary1: Exit Function
    End Select
    Dim StCount&: StCount = UBound(ary1)
    ReDim Preserve ary1(UBound(ary1) + UBound(Ary2) + 1)
    Dim i&
    If IsObject(Ary2(0)) Then
        For i = StCount + 1 To UBound(ary1)
            Set ary1(i) = Ary2(i - StCount - 1)
        Next
    Else
        For i = StCount + 1 To UBound(ary1)
            ary1(i) = Ary2(i - StCount - 1)
        Next
    End If
    JoinAry = ary1
End Function
' mapping 数组
''' @param:Ary-Variant(Of Array)
''' @return:Variant(Of Array)
Function mappedAry(ByVal ary As Variant, ByVal iMap As Variant) As Variant
    If Not IsArray(ary) Or Not IsArray(iMap) Then Exit Function
    Dim CloneAry
    CloneAry = GetRangeAry(ary, 0, UBound(ary))
    Dim ele_Ary()
    Dim mapdata
       mapdata = Array(0, 1, 2, 3, 4, 5, 6, 7, 8)
    '====获取区域====
    Dim mapcells
        mapcells = Array(0, 1, 3, 5, 7, 9, 11, 13, 14)
End Function
' 克隆数组
''' @param:Ary-Variant(Of Array)
''' @return:Variant(Of Array)
Function CloneAry(ByVal ary As Variant) As Variant
    If Not IsArray(ary) Then Exit Function
    CloneAry = GetRangeAry(ary, 0, UBound(ary))
End Function

' 检查两个数组是否相等
''' @param:Ary1-Variant(Of Array)
''' @param:Ary2-Variant(Of Array)
''' @return:Boolean
Function IsAryEqual(ByVal ary1 As Variant, ByVal Ary2 As Variant) As Boolean
    IsAryEqual = False
    If Not IsArray(ary1) Or Not IsArray(Ary2) Then Exit Function
    If Not UBound(ary1) = UBound(Ary2) Then Exit Function
    Dim i&
    For i = 0 To UBound(ary1)
        If Not ary1(i) = Ary2(i) Then Exit Function
    Next
    IsAryEqual = True
End Function

'*****IO相关函数*****
' 获取FileSystemObject对象
''' @return:Object(Of FileSystemObject)
Function GetFso() As Object
    If m_Fso Is Nothing Then Set m_Fso = CreateObject("Scripting.FileSystemObject")
    Set GetFso = m_Fso
End Function

Public Function getRegexp() As Object
    If m_RegEx Is Nothing Then Set m_RegEx = CreateObject("VBScript.RegExp")
    ' 每次返回前重置默认属性，防止调用方之间互相污染
    m_RegEx.Global = True
    m_RegEx.IgnoreCase = False
    m_RegEx.MultiLine = False
    Set getRegexp = m_RegEx
End Function
Public Function getshell()
    Dim shellApp As Object
    Set shellApp = CreateObject("Shell.Application")
    Set getshell = shellApp
End Function
' 创建Scripting.Dictionary对象
''' @param:CompareMode-Long
''' @return:Object(Of Dictionary)
Public Function InitDic(Optional compareMode As Long = vbBinaryCompare) As Object
    Dim dic As Object
    Set dic = CreateObject("Scripting.Dictionary")
    dic.compareMode = compareMode
    Set InitDic = dic
End Function
' 创建ArrayList对象
''' @return:Object(Of ArrayList)
Public Function Initlst() As Object
    Set Initlst = CreateObject("System.Collections.ArrayList")
End Function
' 分割路径名
''' @param:FullPath-完整路径
''' @return:Variant(Of Array(Of String)) (0-路径 1-文件名 2-扩展名)
Function SplitPathName(ByVal fullPath$) As Variant
    Dim path(2) As String
    With GetFso
        path(0) = .GetParentFolderName(fullPath)
        path(1) = .GetBaseName(fullPath)
        path(2) = .GetExtensionName(fullPath)
    End With
    SplitPathName = path
End Function
' 合并路径名
''' @param:Path-Variant(Of Array(Of String)) (0-路径 1-文件名 2-扩展名)
''' @return:完整路径
Function JoinPathName$(ByVal path As Variant)
    If Not IsArray(path) Then Stop ' 输入错误
    If Not UBound(path) = 2 Then Stop ' 输入错误
    JoinPathName = path(0) + "\" + path(1) + "." + path(2)
End Function
' 检查路径是否存在
''' @param:Path-路径
''' @return:Boolean
Function isExists(ByVal path$) As Boolean
    isExists = False
    Dim fso As Object: Set fso = GetFso
    If fso.FileExists(path) Then
        isExists = True: Exit Function ' 文件
    ElseIf fso.FolderExists(path) Then
        isExists = True: Exit Function ' 文件夹
    End If
End Function
Function GetPath(ByVal path$) As String
    GetPath = ""
     Dim fso As Object: Set fso = GetFso
     If isExists(path) Then
         GetPath = path
     Else
         GetPath = fso.CreateFolder(path)
     End If
End Function
'打开并定位到
Sub explorepath(ByVal ipath)
 Dim thisdir, shell, cmd
    thisdir = ""
    Dim fso As Object: Set fso = GetFso
        If fso.FileExists(ipath) Then
            thisdir = ipath
        ElseIf fso.FolderExists(ipath) Then
          Dim Fdl, file
            Set Fdl = fso.GetFolder(ipath)
            For Each file In Fdl.Files
                thisdir = file.path
            Exit For
            Next
        End If
    If thisdir <> "" Then
         Set shell = CreateObject("WScript.Shell")
         cmd = "explorer.exe /select, """ & thisdir & """"
         shell.Run (cmd)
    End If
    Set shell = Nothing
End Sub
'获取用户选择路径
Public Function selFdl()
    selFdl = ""
    Dim shellApp, Fdl
    Set shellApp = CreateObject("Shell.Application")
    Set Fdl = shellApp.BrowseForFolder(0, "选择文件夹", 16, 0)
    If Not Fdl Is Nothing Then
        selFdl = Fdl.Self.path
    End If
End Function
'@@param: oPath-路径
'获取输入路径父级
Public Function ofParentPath(ByVal oPath$)
    Dim idx
    idx = InStrRev(oPath, "\")
If idx > 0 Then
        ofParentPath = Left(oPath, idx)
    Else
        ofParentPath = oPath
    End If
End Function

Sub ClearDir(folderPath As String)
    Dim fso As Object::  Set fso = GetFso()
    ' 检查目录是否存在
    If fso.FolderExists(folderPath) Then
        Dim folder As Object
        Set folder = fso.GetFolder(folderPath)
        ' 删除目录中的所有文件
        Dim file As Object
        For Each file In folder.Files
            fso.DeleteFile file.path, True ' True表示强制删除只读文件
        Next
    End If
End Sub
Function DeleteMe(ByVal path$) As Boolean
DeleteMe = False
On Error Resume Next
    Dim fso As Object: Set fso = GetFso
    If fso.FileExists(path) Then
        fso.DeleteFile path, True
        DeleteMe = True
    End If
    If Error.Number = 0 Then
        DeleteMe = True
    Else
        Err.Clear
    End If
    Err.Clear
On Error GoTo 0
End Function
' 获取新文件名
''' @param:Path-完整路径
''' @return:新的完整路径
Function GetNewName$(ByVal oldPath$)
    Dim path As Variant
    path = SplitPathName(oldPath)
    path(2) = "." & path(2)
    Dim newPath$: newPath = path(0) + "\" + path(1)
    If Not isExists(newPath + path(2)) Then
        GetNewName = newPath + path(2)
        Exit Function
    End If
    Dim tempName$, i&: i = 0
    Do
        i = i + 1
        tempName = newPath + "_" + CStr(i) + path(2)
        If Not isExists(tempName) Then
            GetNewName = tempName
            Exit Function
        End If
    Loop
End Function
' 写入文件
''' @param:Path-完整路径
''' @param:Txt-String
Sub WriteFile(ByVal path$, ByVal txt) '$)
    On Error Resume Next
        Call GetFso.OpenTextFile(path, 2, True).Write(txt)
    On Error GoTo 0
End Sub
' 读取文件
''' @param:Path-完整路径
''' @return:Variant(Of Array(Of String))
Function ReadFile(ByVal path$) As Variant
    On Error Resume Next
    With GetFso.GetFile(path).OpenAsTextStream
        ReadFile = Split(.ReadAll, vbNewLine)
        .Close
    End With
    On Error GoTo 0
End Function
Public Function getuserInput(msg) As String
    Dim UserInput As String
    UserInput = InputBox(msg, "输入提示")
    If UserInput = "" Or UserInput = "0" Then
        getuserInput = ""
    Else
        getuserInput = UserInput
    End If
End Function
' 检查字符串中是否包含指定关键字
' 忽略大小写进行检查
Public Function ExistsKey(ByVal txt As String, ByVal key As String) As Boolean
    ExistsKey = IIf(VBA.InStr(VBA.LCase(txt), VBA.LCase(key)) > 0, True, False)
End Function
'@@ param:ostr-时间格式
Public Function timestamp(Optional ByVal ostr) As String
    Dim FT As String  ' 显式声明变量
    Select Case True
        Case ExistsKey(ostr, "i"): FT = "yymmdd.hhnn"
        Case ExistsKey(ostr, "h"): FT = "yymmdd.hh"
        Case ExistsKey(ostr, "d"): FT = "yymmdd"
        Case ExistsKey(ostr, "s"): FT = "yymmdd.hhnnss"
        Case Else: FT = "yymmdd"  ' 默认格式，避免未赋值情况
    End Select
    timestamp = Format(Now, FT)
End Function
Function isEngPath(ByVal path As String) As Boolean
    Dim i As Long, charCode As Long
    Dim validChars As String
     validChars = "!@#$%^&*()-_=+[]{};:'"",.<>/?\|~\/"    ' 定义允许的英文符号（包括路径分隔符）
    For i = 1 To Len(path)      ' 遍历路径中的每个字符
        charCode = AscW(Mid(path, i, 1))  ' 检查是否为英文字母（A-Z, a-z）
        If (charCode >= 65 And charCode <= 90) Or _
           (charCode >= 97 And charCode <= 122) Then
            GoTo NextChar  ' 等同于 Continue For
        End If
        If charCode >= 48 And charCode <= 57 Then    ' 检查是否为数字（0-9）
            GoTo NextChar  ' 等同于 Continue For
        End If
        If InStr(validChars, Mid(path, i, 1)) > 0 Then    ' 检查是否为允许的英文符号
            GoTo NextChar  ' 等同于 Continue For
        End If
        isEngPath = False          ' 如果都不是，则路径包含非法字符
        Exit Function
NextChar:
    Next i
    ' 所有字符都通过检查
    isEngPath = True
End Function
' 检查字符串是否包含特殊符号
Function HasSpecialChars(ByVal s As String) As Boolean
    Dim validChars As String
    Dim i As Long
    validChars = "!@#$%^&*()-_=+[]{};:'"",.<>/?\|~\/"
    For i = 1 To Len(s)
        If InStr(validChars, Mid(s, i, 1)) > 0 Then
            HasSpecialChars = True
            Exit Function
        End If
    Next i
    HasSpecialChars = False
End Function

' =========================================================================
' 底层通用正则替换辅助函数（内部私有，统一管理全局匹配与异常保护）
' @param s: 原始字符串
' @param pat: 正则表达式模式
' @param rep: 替换目标字符（默认为 "_"）
' =========================================================================
Private Function RegexReplace(ByVal s As String, ByVal pat As String, Optional ByVal rep As String = "_") As String
    If Len(s) = 0 Then
        RegexReplace = ""
        Exit Function
    End If
    
    Dim regEx As Object
    Set regEx = getRegexp()
    With regEx
        .Global = True
        .IgnoreCase = False
        .MultiLine = False
        .Pattern = pat
        RegexReplace = .Replace(s, rep)
    End With
End Function

' =========================================================================
' 1. 替换字符串中的系统非法字符及自定义特殊符号为 "_"
' =========================================================================
Public Function ReplaceSpcChar(ByVal s As String) As String
    ' 1. Windows系统非法: \ / : * ? " < > |
    ' 2. 自定义非法符号: ! @ # 【 】 { } ~ 《 》 ， ^ % & （ ） ( ) 、
    Const PAT_SPC As String = "[\\/:*?""<>|!@#【】{}~《》，\^%&（）\(\)、]+"
    ReplaceSpcChar = RegexReplace(s, PAT_SPC, "_")
End Function

' =========================================================================
' 2. 替换字符串中的所有连续中文字符为 "_"
' =========================================================================
Public Function rmchn(ByVal inputString As String) As String
    Const PAT_CHN As String = "[\u4e00-\u9fa5]+"
    rmchn = RegexReplace(inputString, PAT_CHN, "_")
End Function

' =========================================================================
' 3. 综合清理：同时替换特殊符号（含 Φ）和中文字符为 "_"
' =========================================================================
Public Function ReplaceBadChar(ByVal s As String) As String
    Const PAT_BAD As String = "[\\/:*?""<>|!@#【】Φ{}~《》，\^%&（）\(\)、\u4e00-\u9fa5]+"
    ReplaceBadChar = RegexReplace(s, PAT_BAD, "_")
End Function

' =========================================================================
' 4. 检查输入的路径或字符串是否包含中文字符（顺带优化类型安全与单例复用）
' =========================================================================

' 此函数用于检查输入的路径是否包含中文字符
' 参数: pathToCheck - 需要检查的路径
' 返回值: Boolean 类型，True 表示路径包含中文，False 表示不包含
Public Function isPathchn(ByVal pathToCheck As String) As Boolean
    If Len(pathToCheck) = 0 Then
        isPathchn = False
        Exit Function
    End If
    
    Dim regEx As Object
    Set regEx = getRegexp()
    With regEx
        .Global = False          ' 仅检测是否存在，找到第一个即停止，比 Global=True 更快
        .IgnoreCase = True
        .MultiLine = False
        .Pattern = "[\u4e00-\u9fa5]"
        isPathchn = .Test(pathToCheck)
    End With
End Function


'@iStr string
'获得字符串最后一个"ikey"之前的字符或返回原字符
Function strbflast(str, ikey)
Dim idx
idx = InStrRev(str, ikey)
If idx > 0 Then
        strbflast = Left(str, idx)
    Else
        strbflast = str
    End If
End Function

'@iStr string 原字符串
'@ikey string 分隔符
'返回：第一个ikey之前的字符，未找到则返回原字符串
Function StrBF(istr, ikey)
    Dim pos As Long
    pos = InStr(istr, ikey)
    'StrBF = IIf(pos > 0, Left(istr, pos - 1), istr)
    
    If pos > 0 Then
        StrBF = Left(istr, pos - 1)
    Else
        StrBF = istr
    End If
     
End Function
 '@iStr string
'获得字符串第一个"ikey"之后的内容，若无则原内容
Function StrAF(istr, ikey)
   Dim pos As Long
    pos = InStr(istr, ikey)
    StrAF = IIf(pos > 0, Mid(istr, pos + Len(ikey)), istr)
End Function
Public Function getmd(ByVal ipath_name As String) As Object
    Dim fso As Object: Set fso = GetFso()
    ' 2 = ForWriting(新建/覆盖), 8 = ForAppending(追加), 0 = TristateFalse(ASCII)
    If Not KCL.isExists(ipath_name) Then
        Set getmd = fso.CreateTextFile(ipath_name, True)
    Else
        Set getmd = fso.OpenTextFile(ipath_name, 8, True, 0)
    End If
End Function
Public Sub Appendtext(ByVal tfile As Object, ByVal iText As String)
    If tfile Is Nothing Then Exit Sub
    On Error Resume Next
    tfile.WriteLine iText
    tfile.Close
    On Error GoTo 0
End Sub
' 获取CATIA 程序语言
Function GetLanguage() As String
    GetLanguage = "non"
    If CATIA.Windows.count < 1 Then Exit Function
    GetLanguage = "other"
    CATIA.ActiveDocument.Selection.Clear
    Dim st As String: st = CATIA.StatusBar
    Select Case True
        Case ExistsKey(st, "object"): GetLanguage = "en"
        Case ExistsKey(st, "objet"):: GetLanguage = "fr"
        Case ExistsKey(st, "Objekt"): GetLanguage = "de"
        Case ExistsKey(st, "oggetto"): GetLanguage = "it"
        Case ExistsKey(st, "命令"):    GetLanguage = "ja"
        Case ExistsKey(st, "объект"):  GetLanguage = "ru"
        Case ExistsKey(st, "对象"): GetLanguage = "zh"
        Case Else
            Select Case Len(st)
                Case 13: GetLanguage = "ko"
                Case 23: GetLanguage = "ja"
                Case Else            ' 其他情况
            End Select
    End Select
End Function

Function getVbaDir() As String
    Dim oApc As Object
    Set oApc = GetApc()
    Dim projFilePath As String
    projFilePath = oApc.ExecutingProject.VBProject.fileName
     getVbaDir = GetFso.GetParentFolderName(projFilePath)
End Function
'******* APC/VBE *********
' 获取APC对象
' 参数  :
' 返回值: obj-IApc
Public Function GetApc() As Object
    Set GetApc = Nothing
    Dim COMObjectName$     ' 获取VBA版本对应的COM对象名称
    #If VBA7 Then
        COMObjectName = "MSAPC.Apc.7.1"
    #ElseIf VBA6 Then
        COMObjectName = "MSAPC.Apc.6.2"
    #Else
        MsgBox "不支持当前VBA版本", vbExclamation + vbOKOnly
        Exit Function
    #End If
    Dim Apc As Object: Set Apc = Nothing   ' 获取APC对象
    On Error Resume Next
        Set Apc = CreateObject(COMObjectName)
    On Error GoTo 0
    If Apc Is Nothing Then
        MsgBox "无法获取MSAPC.Apc对象", vbExclamation + vbOKOnly
        Exit Function
    End If
    Set GetApc = Apc
End Function
Function GetVBAprj() As String
    GetVBAprj = ""
    Dim oApc As Object: Set oApc = GetApc()
    If oApc Is Nothing Then Exit Function
    On Error Resume Next
    GetVBAprj = oApc.ExecutingProject.VBProject.fileName
    If GetVBAprj = "" Then GetVBAprj = oApc.ExecutingProject.DisplayName
    On Error GoTo 0
End Function
' 智能打开路径（优先激活已存在窗口）
Sub SmartOPenPath(ByVal strPath As String)
    Dim fso As Object: Set fso = GetFso
    If Len(strPath) > 3 And Right(strPath, 1) = "\" Then
        strPath = Left(strPath, Len(strPath) - 1)
    End If
    If Not (fso.FileExists(strPath) Or fso.FolderExists(strPath)) Then
        MsgBox "路径不存在: " & strPath, vbExclamation
        Exit Sub
    End If
    If Not ActivateExistingWindow(strPath) Then     ' 尝试激活已存在的窗口
        If fso.FileExists(strPath) Then  ' 未找到已存在窗口，执行新打开操作
            OpenFileLocation strPath
        ElseIf fso.FolderExists(strPath) Then
            openDir strPath
        End If
    End If
End Sub

' 检查并激活已存在的窗口
Function ActivateExistingWindow(ByVal strPath As String) As Boolean
    ActivateExistingWindow = False
    Dim w As Object
    On Error Resume Next
    For Each w In CreateObject("Shell.Application").Windows
        If LCase(w.Document.folder.Self.path) = LCase(strPath) Then
            If Err.Number = 0 Then ' 确保路径访问没报错
                 ShowWindow w.hwnd, 1        ' 1 = SW_SHOWNORMAL (普通模式/还原)
                SetForegroundWindow w.hwnd  ' 激活到前台
                ActivateExistingWindow = True
                Exit Function
            End If
            Err.Clear
        End If
    Next
    On Error GoTo 0
End Function

' 打开文件夹
Private Sub openDir(ByVal strPath As String)
    On Error GoTo ErrorHandler
    If InStr(strPath, " ") > 0 Then      ' 处理包含空格的路径
        strPath = """" & strPath & """"
    End If
    shell "explorer.exe " & strPath, vbMaximizedFocus
    Exit Sub
ErrorHandler:
    MsgBox "无法打开路径: " & strPath & vbCrLf & "错误: " & Err.Description, vbExclamation
End Sub

' 打开文件位置并选中文件
Private Sub OpenFileLocation(ByVal strFilePath As String)
    On Error GoTo ErrorHandler
    
    ' 清理首尾空格和多余引号
    strFilePath = Trim(strFilePath)
    strFilePath = Replace(strFilePath, """", "")
    
    ' 用 WScript.Shell 执行，避免 Shell() 自动添加额外引号
    Dim oShell As Object
    Set oShell = CreateObject("WScript.Shell")
    oShell.Run "explorer.exe /select,""" & strFilePath & """", 1, False
    Set oShell = Nothing
    Exit Sub
ErrorHandler:
    MsgBox "无法打开文件位置: " & strFilePath & vbCrLf & "错误: " & Err.Description, vbExclamation
End Sub

' 批量打开多个路径
'Sub OpenMultiple(ParamArray Paths() As Variant)
'    Dim i As Long
'    For i = LBound(Paths) To UBound(Paths)
'        SmartOpen CStr(Paths(i))
'        DoEvents ' 允许系统处理其他事件
'    Next i
'End Sub
Public Function Push_Dic(ByVal dic As Object, _
                          ByVal key As Variant, _
                          ByVal item As Variant) As Object
    If dic.Exists(key) Then
        dic(key) = item
    Else
        dic.Add key, item
    End If
    Set Push_Dic = dic
End Function

Public Function showdict(ByVal odic, Optional ByVal boolShowKeyIndex As Boolean = False)
  Dim keys:   keys = odic.keys
  Dim i As Long
  Dim stIndex As String
  Dim stOutput As String
  stOutput = vbNullString
  
  For i = 0 To odic.count - 1
    If boolShowKeyIndex Then
      stIndex = "(" & i & ")"
    End If
    stOutput = stOutput & keys(i) & stIndex & "  :  "
    If IsObject(odic(keys(i))) Then
      stOutput = stOutput & "[" & showdict(odic(keys(i)), boolShowKeyIndex) & "]"
    Else
      stOutput = stOutput & odic(keys(i))
    End If
        stOutput = stOutput & "; " & "_" & vbNewLine
  Next i
  showdict = stOutput
  Debug.Print showdict
End Function

' 获取Brep名称
''' @param:MyBRepName-String
''' @return:String
Public Function GetBrepName(MyBRepName As String) As String
    MyBRepName = Replace(MyBRepName, "Selection_", "")
    MyBRepName = Left(MyBRepName, InStrRev(MyBRepName, "));"))
    MyBRepName = MyBRepName + ");WithPermanentBody;WithoutBuildError;WithSelectingFeatureSupport;MFBRepVersion_CXR15)"
    GetBrepName = MyBRepName
End Function
Function getmdl(Optional ByVal modName As String = "")
  Set getmdl = Nothing
    Dim Apc As Object: Set Apc = KCL.GetApc()
    Dim ExecPjt As Object: Set ExecPjt = Apc.ExecutingProject
    On Error Resume Next
     Dim mdl:
     If modName = "" Then
        Set mdl = ExecPjt.VBProject.VBE.Activecodepane.CodeModule
     Else
        Set mdl = ExecPjt.VBProject.VBComponents(modName)
    End If
        Error.Clear
    On Error GoTo 0
    If mdl Is Nothing Then Exit Function
   Set getmdl = mdl
End Function

Public Function getDecCode(modName)
 Dim DecCnt
   Dim mdl:  Set mdl = KCL.getmdl(modName)
    If mdl Is Nothing Then Exit Function
        DecCnt = mdl.CodeModule.CountOfDeclarationLines ' 获取声明行数
    If DecCnt < 1 Then Exit Function
        getDecCode = mdl.CodeModule.lines(1, DecCnt) ' 获取声明代码
End Function

Public Function getbf1stproc(modName)
    getbf1stproc = ""
    Dim mdl:  Set mdl = KCL.getmdl(modName)
    Dim codemod, i As Long, procName, startline As Long
    Dim prockind As Long
    If mdl Is Nothing Then Exit Function
    Set codemod = mdl.CodeModule
    For i = 1 To codemod.CountOfLines
    procName = codemod.ProcOfLine(i, prockind)
        If procName <> "" Then
            startline = codemod.ProcBodyLine(procName, prockind)
            Exit For
        End If
    Next
    If startline < 1 Then Exit Function
        getbf1stproc = codemod.lines(1, startline - 1) ' 获取到第一个函数的所有代码行
End Function

' ═══ 新的统一UI引擎工厂函数 ═══
' 用法与 newFrm 平行，返回 Cls_DynaWD 实例
' 模态弹窗示例:  Set oWD = KCL.new_spWD("OTH_Minibox") : oWD.Show
' 工具栏示例:    Set oWD = KCL.new_spWD("OTH_ivhideshow") : oWD.ShowToolbar mdlname, mapMdl, mapFunc
' 纯代码示例:    Set oWD = KCL.new_spWD() : oWD.AddUIElement "Button","btn1","确定" : oWD.Show

Public Function new_spWD(Optional ByVal modName As String = "", Optional ByVal isVertical = False)
    Dim oWD As Cls_DynaWD: Set oWD = New Cls_DynaWD
    If modName <> "" Then
        oWD.getUIcfgfromModDEC modName
    End If
    If isVertical Then oWD.isVertical = True
    Set new_spWD = oWD
End Function

' =========================================================================
' 解析十六进制颜色为 RGB 数组 Array(R, G, B)（核心基础函数）
' 适用场景：CATIA VisProperties.SetRealColor(r, g, b, 1) 等需要独立分量的接口
' 返回值：成功返回 0~255 的三元素数组；格式非法时返回 Empty（可用 IsEmpty 判断）
' =========================================================================
Public Function ParseBDcolor(ByVal hexStr As String) As Variant
    ParseBDcolor = Empty
    hexStr = Replace(Trim(hexStr), "#", "")
    If Len(hexStr) <> 6 Then Exit Function
    
    ' 严格校验是否为纯十六进制字符（防止 Val 遇到非法字符静默转成 0）
    Dim i As Long, ch As String
    For i = 1 To 6
        ch = UCase$(Mid$(hexStr, i, 1))
        If Not ((ch >= "0" And ch <= "9") Or (ch >= "A" And ch <= "F")) Then
            Exit Function
        End If
    Next i
    
    Dim r As Long, g As Long, b As Long
    r = CLng("&H" & Mid$(hexStr, 1, 2))
    g = CLng("&H" & Mid$(hexStr, 3, 2))
    b = CLng("&H" & Mid$(hexStr, 5, 2))
    
    ParseBDcolor = Array(r, g, b)
End Function

' =========================================================================
' 解析十六进制颜色为 VBA 长整型颜色值（复用 ParseBDcolor）
' 适用场景：UserForm / ActiveX 控件的 BackColor、ForeColor 属性
' 返回值：成功返回 Long 型颜色值；格式非法时返回 Empty（与原代码保持一致）
' =========================================================================
Public Function ParseHex(ByVal hexStr As String) As Variant
    Dim rgbArr As Variant
    rgbArr = ParseBDcolor(hexStr)
    
    If IsEmpty(rgbArr) Then
        ParseHex = Empty
    Else
        ParseHex = rgb(rgbArr(0), rgbArr(1), rgbArr(2))
    End If
End Function


' --- UI Parsing Helpers ---'
'返回一个列表对象，每个元素是字典，包含：
'Type：控件类型（经过 GetControlType 转换）
'Name: 控件名称
'Caption: 显示文字
'Color: 颜色 (可选)
' --- UI Parsing Helpers ---'
Function ParseUIConfig(ByVal code As String) As Object
    Dim regEx As Object, matches As Object, match As Object
    Dim CtrCfg As Object, cfglst As Object
    Set cfglst = KCL.Initlst
    Set regEx = KCL.getRegexp
    With regEx
        .Global = True
        .MultiLine = True
        .Pattern = "^\s*'\s*%UI\s+(\w+)\s+(\w+)\s+(.+?)(?:\s+(#[0-9a-fA-F]{6}))?\s*$"
        '      "^\s*'\s*%UI\s+(\w+)\s+(\w+)\s+(.*)$"
    End With
    If regEx.Test(code) Then
        Set matches = regEx.Execute(code)
        For Each match In matches
            Set CtrCfg = KCL.InitDic
            CtrCfg.Add "Type", GetControlType(match.SubMatches(0))
            CtrCfg.Add "Name", match.SubMatches(1)
            CtrCfg.Add "Caption", VBA.Trim(match.SubMatches(2))
            CtrCfg.Add "Color", VBA.Trim(match.SubMatches(3))
            Debug.Print CtrCfg("Color")
            cfglst.Add CtrCfg
        Next
    End If
    Set ParseUIConfig = cfglst
End Function

Function ParseUITitle(ByVal code As String) As String
    Dim regEx As Object, matches As Object, match As Object, itl
    Set regEx = KCL.getRegexp
    With regEx
        .Global = True
        .MultiLine = True
        .Pattern = "^\s*'\s*%Title\s+(.*)$"
    End With
    itl = "请问如何执行"
    If regEx.Test(code) Then
        Set matches = regEx.Execute(code)
        For Each match In matches
            itl = match.SubMatches(0)
        Next
    End If
    ParseUITitle = itl
End Function

Function GetControlType(ByVal alias As String) As String
    alias = LCase(alias)
    Select Case alias
        Case "button", "btn", "cmd": GetControlType = "Forms.CommandButton.1"
        Case "label", "lbl": GetControlType = "Forms.Label.1"
        Case "text", "txt", "textbox": GetControlType = "Forms.TextBox.1"
        Case "checkbox", "chk": GetControlType = "Forms.CheckBox.1"
        Case Else: GetControlType = "Forms.Label.1"
    End Select
End Function


' 获取测量工具
Public Function GetMeas(ByVal itm As Object) As Object
    Set GetMeas = Nothing
    If Not itm Is Nothing Then
        On Error Resume Next
        Dim spa As Object: Set spa = CATIA.ActiveDocument.GetWorkbench("SPAWorkbench")
        Dim ref: Set ref = GetParent_Of_T(itm, "Part").CreateReferenceFromObject(itm)
        Set GetMeas = spa.GetMeasurable(ref)
        On Error GoTo 0
    End If
End Function

' 获取长度
Public Function getlength(ByVal itm As Object) As Double
    getlength = 0
    Dim meas As Object: Set meas = GetMeas(itm)
    If Not meas Is Nothing Then getlength = meas.Length
End Function

' =========================================================================
' 加固后的 CatiaFreeze 与 CATquick（可直接替换 KCL 末尾对应函数）
' =========================================================================
Public Function CATquick(ByVal Quick As Boolean, Optional ByVal updateCap As Boolean = False) As Boolean
    On Error Resume Next
    Dim setcls As Object: Set setcls = CATIA.SettingControllers
    Dim Asmg As Object: Set Asmg = setcls.item("CATAsmGeneralSettingCtrl")
    Dim Vismg As Object: Set Vismg = setcls.item("CATVizVisualizationSettingCtrl")
    Dim btnCaption As String
    
    If Quick Then
        CATIA.RefreshDisplay = False
        CATIA.HSOSynchronized = False
        If Not Asmg Is Nothing Then Asmg.AutoUpdateMode = 0 ' 0: catManualUpdate
        If Not Vismg Is Nothing Then Vismg.Viz3DFixedAccuracy = 5
        btnCaption = "屏幕更新(关)"
    Else
        CATIA.RefreshDisplay = True
        CATIA.HSOSynchronized = True
        If Not Asmg Is Nothing Then Asmg.AutoUpdateMode = 1 ' 1: catAutomaticUpdate
        If Not Vismg Is Nothing Then Vismg.Viz3DFixedAccuracy = 0.2
        btnCaption = "屏幕更新(开)"
    End If
    
    If Not g_Btn Is Nothing Then
        If updateCap = True Then g_Btn.Caption = btnCaption
    End If
    Set g_Btn = Nothing
    
    If Not CATIA.ActiveWindow Is Nothing Then
        If Not CATIA.ActiveWindow.ActiveViewer Is Nothing Then
            CATIA.ActiveWindow.ActiveViewer.Update
        End If
    End If
    Err.Clear
    On Error GoTo 0
    CATquick = Quick
End Function

Public Sub CatiaFreeze(Optional ByVal ison As Boolean = True)
    On Error Resume Next
    If ison = True Then
        If CATIA.RefreshDisplay = True Then
            CATIA.DisplayFileAlerts = False
            CATIA.RefreshDisplay = False
            CATIA.HSOSynchronized = False
        End If
    Else
        CATIA.DisplayFileAlerts = True
        CATIA.RefreshDisplay = True
        CATIA.HSOSynchronized = True
        If Not CATIA.ActiveWindow Is Nothing Then
            If Not CATIA.ActiveWindow.ActiveViewer Is Nothing Then
                CATIA.ActiveWindow.ActiveViewer.Update
            End If
        End If
    End If
    Err.Clear
    On Error GoTo 0
End Sub
