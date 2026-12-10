Attribute VB_Name = "OTH_NewBH"
'Attribute VB_Name = "OTH_NewBH"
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
Private prj
Private Const mdlname As String = "OTH_NewBH"
Sub NewBH()
    prj = KCL.getuserInput("请输入项目名称"): If prj = "" Then Exit Sub
    Dim Tree As Object: Set Tree = ParsePn(KCL.getDecCode(mdlname))
    Dim PStack As Object: Set PStack = KCL.InitDic
    Dim k, oprd As Object, ref As Object, fast As Object
    For Each k In Tree.keys
        Set oprd = AddNode(PStack, Tree(k))
        If InStr(1, k, "_ref", 1) > 0 Then Set ref = oprd
        If InStr(1, k, "_Patterns", 1) > 0 Then Set fast = oprd
    Next
    If Not (ref Is Nothing Or fast Is Nothing) Then
        CATIA.ActiveDocument.Selection.Add ref: CATIA.ActiveDocument.Selection.Copy
        CATIA.ActiveDocument.Selection.Clear: CATIA.ActiveDocument.Selection.Add fast
        CATIA.ActiveDocument.Selection.Paste: CATIA.ActiveDocument.Selection.Clear
    End If
    If PStack.Exists(1) Then Call recurInitPrd(PStack(1))
End Sub

Function AddNode(PStack, d)
    Dim L%: L = IIf(d.Exists("Level"), CInt(d("Level")), 1)
    Dim oprd, par, TP$: TP = "Product"
    If L < 1 Then L = 1
    If L = 1 Then
        Set oprd = CATIA.Documents.Add("Product").Product:  Set PStack(1) = oprd
    Else
        Set par = PStack(IIf(PStack.Exists(L - 1), L - 1, 1))
        If d.Exists("Type") Then
            If VBA.UCase(VBA.Trim(d("Type"))) = "T" Then TP = "Part"
            If VBA.UCase(VBA.Trim(d("Type"))) = "C" Then TP = "Component"
        End If
        If TP = "Component" Then Set oprd = par.Products.AddNewProduct("") Else Set oprd = par.Products.AddNewComponent(TP, "")
       Set PStack(L) = oprd
    End If
    On Error Resume Next
    oprd.Name = d("Name")
    With oprd.ReferenceProduct
        .partNumber = prj & d("PartNumber"): .Nomenclature = d("Nomenclature"): .Definition = d("Definition")
    End With
    oprd.Update
    Set AddNode = oprd
End Function

Private Function ParsePn(c$) As Object
    Dim RE As Object, m, lst, curL%, h(20) As Integer, curI%
    Set RE = CreateObject("VBScript.RegExp"): Set lst = KCL.InitDic(1)
    RE.Global = True: RE.MultiLine = True: RE.Pattern = "^(\s*)'\s*%info\s+([^,]*),+([^,]*),+([^,]*),+([^,]*),+([^,\r\n]*).*$"
    If RE.test(c) Then
        h(0) = -1: h(1) = 0
        For Each m In RE.Execute(c)
            curI = Len(m.SubMatches(0))
            curL = GetLev(curI, curL, h)
            Dim d: Set d = KCL.InitDic(1)
            d.Add "Level", curL: d.Add "Type", VBA.Trim(m.SubMatches(1)): d.Add "PartNumber", VBA.Trim(m.SubMatches(2))
            d.Add "Nomenclature", VBA.Trim(m.SubMatches(3)): d.Add "Definition", VBA.Trim(m.SubMatches(4)): d.Add "Name", VBA.Trim(m.SubMatches(5))
            lst.Add d("PartNumber"), d
        Next
    End If
    Set ParsePn = lst
End Function

Private Function GetLev(ByVal i As Integer, ByVal L As Integer, ByRef h() As Integer) As Integer
    If L = 0 Or i > h(L) Then
        L = L + 1: If L > UBound(h) Then L = UBound(h)
        h(L) = i
    Else
        While L > 1 And h(L) > i: L = L - 1: Wend
    End If
    GetLev = L
End Function


