Attribute VB_Name = "OTH_NewBH"
'{GP:6}
'{Ep:NewBH}
'{Caption:新电池箱体}
'{ControlTipText:新建一个电池箱体的结构树}
'{BackColor:}
'======零件号信息
' %info P,_0000, _Housing_Asm,箱体组件,Housing_Asm
      ' %info T,_0001,locator,定位零件,locator
      ' %info P,_Pack,Pack_system,整包方案,Pack_system
      ' %info P,_Packaging, packaging,包络定义,packaging
      ' %info P,_9000, Upper_Housing_Asm,上箱体总成,Upper_Housing_Asm
            '%info t,_9101, Upper_Housing, 上箱体, Upper_Housing
      ' %info P,_8000,Lower_Housing_Asm,下箱体总成,Lower_Housing_Asm
           ' %info t,_ref, Ref,参考,Ref
           ' %info P,_G8100,Frames,框架组件,Frames
                ' %info T,_8101,FRONT FRAME,前边框,FRONT FRAME
                ' %info T,_8102,REAR FRAME,后边框,REAR FRAME
                ' %info T,_8103,RH FRAME,右边框,RH FRAME
                ' %info T,_8104,LH FRAME,左边框,LH FRAME
                ' %info T,_8111,Xmember 1,横梁1,Xmember 1
                ' %info T,_8112,Xmember 2,横梁2,Xmember 2
                ' %info T,_8113,Xmember 3,横梁3,Xmember 3
           ' %info C,_G8200,Group_others,其他组件,Group_others
           ' %info P,_G8400,Bottom_components,底部组件,Bottom_components
           ' %info t,_8501,Welding_Seams, 焊缝,Welding_Seams
           ' %info t,_8502,SPot_Welding,点焊,Spot_Welding
           ' %info t,_8503,Adhesive,胶水,adhesive
           ' %info C,_G8600,Group_fasteners,紧固件组合,Group_Fasteners
      ' %info c,_Abandon,Abandoned,废案,Abandoned
      ' %info c,_Patterns,Fasteners,紧固件阵列,Fasteners_Pattern
Option Explicit
Private m_ProjectPrefix As String
Private Const MODULE_NAME As String = "OTH_NewBH"
Public Sub NewBH()
    m_ProjectPrefix = Trim$(KCL.getuserInput("请输入项目名称"))
    If m_ProjectPrefix = "" Then Exit Sub
    Dim treeSpecDict As Object
    Set treeSpecDict = ParsePartNumberSpecs(KCL.getDecCode(MODULE_NAME))
    If treeSpecDict.count = 0 Then Exit Sub
    On Error GoTo ErrHandler
    KCL.CatiaFreeze True
    Dim levelStack As Object: Set levelStack = KCL.InitDic
    Dim partNumKey As Variant
    Dim createdPrd As Object
    Dim refNode As Object
    Dim patternNode As Object
    For Each partNumKey In treeSpecDict.keys
        Set createdPrd = AddTreeNode(levelStack, treeSpecDict(partNumKey))
        If InStr(1, CStr(partNumKey), "_ref", vbTextCompare) > 0 Then Set refNode = createdPrd
        If InStr(1, CStr(partNumKey), "_Patterns", vbTextCompare) > 0 Then Set patternNode = createdPrd
    Next partNumKey
    If Not (refNode Is Nothing Or patternNode Is Nothing) Then
        Dim docSel As Selection: Set docSel = CATIA.ActiveDocument.Selection
        CATIA.HSOSynchronized = True
        docSel.Clear
        docSel.Add refNode
        docSel.Copy
        docSel.Clear
        docSel.Add patternNode
        docSel.Paste
        docSel.Clear
        CATIA.HSOSynchronized = False
    End If
    If levelStack.Exists(1) Then
        InitProductTreeRecursive levelStack(1)
        On Error Resume Next
        levelStack(1).Update
        On Error GoTo ErrHandler
    End If
    KCL.CatiaFreeze False
    MsgBox "电池箱体结构树 [" & m_ProjectPrefix & "] 创建并初始化完成！", vbInformation, "执行完成"
    Exit Sub
ErrHandler:
    Dim errDesc As String: errDesc = Err.Description
    On Error Resume Next
    KCL.CatiaFreeze False
    On Error GoTo 0
    MsgBox "新建电池箱体结构树时发生异常：" & errDesc, vbCritical, MODULE_NAME
End Sub
Private Sub InitProductTreeRecursive(ByVal targetPrd As Object)
    If targetPrd Is Nothing Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    PDM.initPrd targetPrd
    Dim childProducts As Products: Set childProducts = targetPrd.Products
    Dim childIdx As Long
    For childIdx = 1 To childProducts.count
        InitProductTreeRecursive childProducts.item(childIdx)
    Next childIdx
End Sub
Private Function AddTreeNode(ByVal levelStack As Object, ByVal nodeSpec As Object) As Object
    Dim nodeLevel As Integer
    nodeLevel = IIf(nodeSpec.Exists("Level"), CInt(nodeSpec("Level")), 1)
    If nodeLevel < 1 Then nodeLevel = 1
    Dim newPrd As Object
    Dim parentPrd As Object
    Dim docType As String: docType = "Product"
    If nodeLevel = 1 Then
        Set newPrd = CATIA.Documents.Add("Product").Product
        Set levelStack(1) = newPrd
    Else
        Set parentPrd = levelStack(IIf(levelStack.Exists(nodeLevel - 1), nodeLevel - 1, 1))
        If nodeSpec.Exists("Type") Then
            If VBA.UCase(VBA.Trim(nodeSpec("Type"))) = "T" Then docType = "Part"
            If VBA.UCase(VBA.Trim(nodeSpec("Type"))) = "C" Then docType = "Component"
        End If
        If docType = "Component" Then
            Set newPrd = parentPrd.Products.AddNewProduct("")
        Else
            Set newPrd = parentPrd.Products.AddNewComponent(docType, "")
        End If
        Set levelStack(nodeLevel) = newPrd
    End If
    On Error Resume Next
    newPrd.Name = nodeSpec("Name")
    With newPrd.ReferenceProduct
        .partNumber = m_ProjectPrefix & nodeSpec("PartNumber")
        .Nomenclature = nodeSpec("Nomenclature")
        .Definition = nodeSpec("Definition")
    End With
    On Error GoTo 0
    Set AddTreeNode = newPrd
End Function
Private Function ParsePartNumberSpecs(ByVal headerCode As String) As Object
    Dim regexObj As Object
    Dim matchItem As Object
    Dim specDict As Object
    Dim indentHistory(20) As Integer
    Dim currentLevel As Integer
    Dim currentIndent As Integer
    Set regexObj = CreateObject("VBScript.RegExp")
    Set specDict = KCL.InitDic(1)
    regexObj.Global = True
    regexObj.MultiLine = True
    regexObj.Pattern = "^(\s*)'\s*%info\s+([^,]*),+([^,]*),+([^,]*),+([^,]*),+([^,\r\n]*).*$"

    If regexObj.Test(headerCode) Then
        indentHistory(0) = -1: indentHistory(1) = 0
        For Each matchItem In regexObj.Execute(headerCode)
            currentIndent = Len(matchItem.SubMatches(0))
            currentLevel = ResolveIndentLevel(currentIndent, currentLevel, indentHistory)
            Dim nodeSpec As Object: Set nodeSpec = KCL.InitDic(1)
            nodeSpec.Add "Level", currentLevel
            nodeSpec.Add "Type", VBA.Trim(matchItem.SubMatches(1))
            nodeSpec.Add "PartNumber", VBA.Trim(matchItem.SubMatches(2))
            nodeSpec.Add "Nomenclature", VBA.Trim(matchItem.SubMatches(3))
            nodeSpec.Add "Definition", VBA.Trim(matchItem.SubMatches(4))
            nodeSpec.Add "Name", VBA.Trim(matchItem.SubMatches(5))
            specDict.Add nodeSpec("PartNumber"), nodeSpec
        Next matchItem
    End If
    Set ParsePartNumberSpecs = specDict
End Function
Private Function ResolveIndentLevel(ByVal currentIndent As Integer, ByVal currentLevel As Integer, ByRef indentHistory() As Integer) As Integer
    If currentLevel = 0 Or currentIndent > indentHistory(currentLevel) Then
        currentLevel = currentLevel + 1
        If currentLevel > UBound(indentHistory) Then currentLevel = UBound(indentHistory)
        indentHistory(currentLevel) = currentIndent
    Else
        While currentLevel > 1 And indentHistory(currentLevel) > currentIndent
            currentLevel = currentLevel - 1
        Wend
    End If
    ResolveIndentLevel = currentLevel
End Function
