Attribute VB_Name = "OTH_Minibox"

'{GP:6}
'{Ep:cRMinibox}
'{Caption:最小包络体}
'{ControlTipText:一键创建最小包络体}
'{BackColor:}
' %UI Label lbL_jpzcs  键盘造车手出品
' %UI txt txt_size  null
' %UI Button btnOK  创建最小包络体
' %UI Button btn_onlySize 只输出尺寸
' %UI Button btncancel  取消
Option Explicit
Private Const MINBODYNAME As String = "MinimumBox"
Private Const TMP_HB_NAME As String = "_tmp_Minibox_Planes"
Private Const dynaExtrum As Double = 1000000#
Private Const mdlname As String = "OTH_Minibox"
Private Type mCoord
    X As Double
    Y As Double
    Z As Double
End Type
Private Type Box3D
    Min As mCoord
    Max As mCoord
    IsValid As Boolean
End Type
' ==============================================================================
' Main Entry Point
' ==============================================================================
Public Sub cRMinibox()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    On Error GoTo ErrorHandler
    Dim workDoc As PartDocument
    Dim prod As Product
    Dim msg As String: msg = "请选择要创建包络尺寸的产品"
    Dim osel As Selection: Set osel = CATIA.ActiveDocument.Selection
    If KCL.checkDocType("PartDocument") Then
        Set prod = CATIA.ActiveDocument.Product
    ElseIf KCL.checkDocType("ProductDocument") Then
        Set prod = KCL.SelectItem(msg, "Product")
        If prod Is Nothing Then Exit Sub
    Else
        Exit Sub
    End If
    Dim toCbox As Boolean: toCbox = False
    Dim oWD As Object: Set oWD = KCL.new_spWD(mdlname)
    oWD.Show
    Select Case oWD.btnClicked
        Case "btnOK"
            On Error Resume Next
            Set workDoc = prod.ReferenceProduct.Parent
            Err.Clear
            On Error GoTo ErrorHandler
            If workDoc Is Nothing Then Set workDoc = InitPartDoc(prod)
            toCbox = True
        Case "btn_onlySize"
            Set workDoc = KCL.get_aPartDoc
            If workDoc Is Nothing Then
                MsgBox "当前装配体中未找到可用的零件文档用于测量计算！", vbExclamation, "提示"
                Exit Sub
            End If
            toCbox = False
        Case Else
            Exit Sub
    End Select
    KCL.CatiaFreeze True
    Dim workPt As part: Set workPt = workDoc.part
    Dim targetBodies As Collection
    Set targetBodies = GetBodies(prod)
    If targetBodies Is Nothing Then
        KCL.CatiaFreeze False
        Exit Sub
    End If
    Dim ax As AxisSystem
    Set ax = GetAxis(workDoc)
    Dim totalBox As Box3D
    totalBox = GetMaxSize_Bodies(workPt, targetBodies, ax)
    If Not totalBox.IsValid Then
        KCL.CatiaFreeze False
        MsgBox "无法计算包络体 (未找到有效实体几何)。", vbExclamation
        Exit Sub
    End If
    If toCbox Then
        Dim minBody As body
        Dim bdy As AnyObject
        Set bdy = KCL.getItm(MINBODYNAME, workPt.bodies)
        If Not KCL.IsNothing(bdy) Then
            CATIA.HSOSynchronized = True
            osel.Clear
            osel.Add bdy
            osel.Delete
            osel.Clear
            CATIA.HSOSynchronized = False
        End If
        Set minBody = workPt.bodies.Add
        minBody.Name = MINBODYNAME
        ChangeColor minBody
        Dim supportRef As Reference
        If ax Is Nothing Then
            Set supportRef = workPt.CreateReferenceFromGeometry(workPt.OriginElements.PlaneXY)
        Else
            Dim AxPlnRefs As Variant
            AxPlnRefs = GetAxisPlaneRefs(ax)
            Set supportRef = AxPlnRefs(0)
        End If
        Dim skt As Sketch: Set skt = InitSketch(minBody.Sketches, supportRef, ax)
        InitBox2D skt, totalBox
        InitPad minBody, skt, totalBox
        workPt.Update
        workPt.InWorkObject = minBody
    End If
    KCL.CatiaFreeze False
    Dim iSize As mCoord
    With totalBox
        iSize.X = .Max.X - .Min.X
        iSize.Y = .Max.Y - .Min.Y
        iSize.Z = .Max.Z - .Min.Z
    End With
    If toCbox Then MsgBox "最小包络体创建完成！", vbInformation, "执行完成"
    oWD.Alert Format(iSize.X, "0.00") & " x " & _
              Format(iSize.Y, "0.00") & " x " & _
              Format(iSize.Z, "0.00")
    Exit Sub
ErrorHandler:
    Dim errDesc As String: errDesc = Err.Description
    On Error Resume Next
    KCL.CatiaFreeze False
    On Error GoTo 0
    MsgBox "Error in OTH_Minibox: " & errDesc, vbCritical, mdlname
End Sub
' ==============================================================================
' Core Logic (复用6个基准方程平面 + 测完自动销毁，防止残留垃圾特征)
' ==============================================================================
Private Function GetMaxSize_Bodies( _
    ByVal pt As part, _
    ByVal bodies As Collection, _
    ByVal ax As AxisSystem) As Box3D
    Dim Dirs(5) As mCoord
    Dirs(0) = CreatePoint3D(-1, 0, 0)
    Dirs(1) = CreatePoint3D(1, 0, 0)
    Dirs(2) = CreatePoint3D(0, -1, 0)
    Dirs(3) = CreatePoint3D(0, 1, 0)
    Dirs(4) = CreatePoint3D(0, 0, -1)
    Dirs(5) = CreatePoint3D(0, 0, 1)
    Dim axRef As Reference
    If Not ax Is Nothing Then
        Set axRef = pt.CreateReferenceFromObject(ax)
    End If
    ' 创建临时几何集统一存放6个测量平面，测完后整体销毁
    Dim tmpHB As HybridBody
    Set tmpHB = pt.HybridBodies.Add()
    tmpHB.Name = TMP_HB_NAME
    Dim plnRefs(5) As Reference
    Dim i As Long
    Dim pln As HybridShapePlaneEquation
    For i = 0 To 5
        Set pln = CreatePlane(pt, tmpHB, axRef, Dirs(i).X, Dirs(i).Y, Dirs(i).Z)
        Set plnRefs(i) = pt.CreateReferenceFromObject(pln)
    Next i
    Dim spa As AnyObject
    Set spa = pt.Parent.GetWorkbench("SPAWorkbench")
    Dim globalBox As Box3D
    globalBox.IsValid = False
    Dim currentBodyBox As Box3D
    Dim bdy As body
    Dim bdyPt As part
    Dim bdyMeas As AnyObject
    Dim dist As Double
    Dim limits(5) As Double
    For Each bdy In bodies
        Set bdyPt = KCL.GetParent_Of_T(bdy, "Part")
        Set bdyMeas = spa.GetMeasurable(bdyPt.CreateReferenceFromObject(bdy))
        For i = 0 To 5
            dist = bdyMeas.GetMinimumDistance(plnRefs(i))
            limits(i) = (dynaExtrum - dist) * IIf(i Mod 2 = 0, -1, 1)
        Next i
        currentBodyBox.Min.X = limits(0)
        currentBodyBox.Max.X = limits(1)
        currentBodyBox.Min.Y = limits(2)
        currentBodyBox.Max.Y = limits(3)
        currentBodyBox.Min.Z = limits(4)
        currentBodyBox.Max.Z = limits(5)
        currentBodyBox.IsValid = True
        globalBox = UpdateBox(globalBox, currentBodyBox)
    Next bdy
    ' 清理临时几何集及6个辅助平面
    On Error Resume Next
    Dim sel As Selection: Set sel = CATIA.ActiveDocument.Selection
    Dim prevHSO As Boolean: prevHSO = CATIA.HSOSynchronized
    CATIA.HSOSynchronized = True
    sel.Clear
    sel.Add tmpHB
    sel.Delete
    sel.Clear
    CATIA.HSOSynchronized = prevHSO
    On Error GoTo 0
    GetMaxSize_Bodies = globalBox
End Function
Private Function UpdateBox(CurrentBox As Box3D, NewBox As Box3D) As Box3D
    If Not CurrentBox.IsValid Then
        UpdateBox = NewBox
        Exit Function
    End If
    Dim result As Box3D
    result = CurrentBox
    result.Min.X = Min(result.Min.X, NewBox.Min.X)
    result.Max.X = Max(result.Max.X, NewBox.Max.X)
    result.Min.Y = Min(result.Min.Y, NewBox.Min.Y)
    result.Max.Y = Max(result.Max.Y, NewBox.Max.Y)
    result.Min.Z = Min(result.Min.Z, NewBox.Min.Z)
    result.Max.Z = Max(result.Max.Z, NewBox.Max.Z)
    result.IsValid = True
    UpdateBox = result
End Function
' ==============================================================================
' Geometry Creation
' ==============================================================================
Private Sub InitBox2D(ByVal skt As Sketch, box As Box3D)
    Dim fact2D As Factory2D
    Set fact2D = skt.OpenEdition()
    Dim pnt2D(3) As Point2D
    Set pnt2D(0) = fact2D.CreatePoint(box.Min.X, box.Min.Y)
    Set pnt2D(1) = fact2D.CreatePoint(box.Min.X, box.Max.Y)
    Set pnt2D(2) = fact2D.CreatePoint(box.Max.X, box.Max.Y)
    Set pnt2D(3) = fact2D.CreatePoint(box.Max.X, box.Min.Y)
    Dim consts As Constraints
    Set consts = skt.Constraints
    InitLine2D fact2D, consts, pnt2D(0), pnt2D(1)
    InitLine2D fact2D, consts, pnt2D(1), pnt2D(2)
    InitLine2D fact2D, consts, pnt2D(2), pnt2D(3)
    InitLine2D fact2D, consts, pnt2D(3), pnt2D(0)
    skt.CloseEdition
End Sub
Private Sub InitPad(ByVal bdy As body, ByVal skt As Sketch, box As Box3D)
    Dim pt As part
    Set pt = KCL.GetParent_Of_T(bdy, "Part")
    Dim Fact As ShapeFactory
    Set Fact = pt.ShapeFactory
    Dim pad As pad
    Set pad = Fact.AddNewPad(skt, box.Max.Z)
    pad.DirectionOrientation = catRegularOrientation
    Dim MinZ As Length
    Set MinZ = pad.SecondLimit.Dimension
    MinZ.Value = box.Min.Z * -1
End Sub
Private Sub InitLine2D( _
    ByVal fact2D As Factory2D, _
    ByVal csts As Constraints, _
    ByVal pntSt As Point2D, _
    ByVal pntEd As Point2D)
    Dim pntStVri As Variant: Set pntStVri = pntSt
    Dim posSt(1) As Variant
    pntStVri.GetCoordinates posSt
    Dim pntEdVri As Variant: Set pntEdVri = pntEd
    Dim posEd(1) As Variant
    pntEdVri.GetCoordinates posEd
    If Dist2D_Ary2Ary(posSt, posEd) < 0.001 Then Exit Sub
    Dim line As Line2D
    Set line = fact2D.CreateLine(posSt(0), posSt(1), posEd(0), posEd(1))
    line.StartPoint = pntSt
    line.EndPoint = pntEd
    Dim ax2D As Axis2D
    Set ax2D = KCL.GetParent_Of_T(csts, "Sketch").GeometricElements.item(1)
    Select Case True
        Case Abs(posSt(0) - posEd(0)) < 0.001
            InitConstraint csts, catCstTypeVerticality, line, ax2D.VerticalReference
            InitConstraint csts, catCstTypeDistance, ax2D.VerticalReference, line, posSt(0)
        Case Abs(posSt(1) - posEd(1)) < 0.001
            InitConstraint csts, catCstTypeHorizontality, line, ax2D.HorizontalReference
            InitConstraint csts, catCstTypeDistance, ax2D.HorizontalReference, line, posSt(1)
    End Select
End Sub
' ==============================================================================
' Helpers & Utilities
' ==============================================================================
Private Function CreatePoint3D(ByVal X As Double, ByVal Y As Double, ByVal Z As Double) As mCoord
    CreatePoint3D.X = X
    CreatePoint3D.Y = Y
    CreatePoint3D.Z = Z
End Function
Private Function Min(ByVal A As Double, ByVal b As Double) As Double
    If A < b Then Min = A Else Min = b
End Function
Private Function Max(ByVal A As Double, ByVal b As Double) As Double
    If A > b Then Max = A Else Max = b
End Function
Private Function GetAxis(ByVal doc As PartDocument) As AxisSystem
    Dim pt As part: Set pt = doc.part
    Dim axiss As AxisSystems: Set axiss = pt.AxisSystems
    If axiss.count > 0 Then
        Set GetAxis = axiss.item(1)
    Else
        Set GetAxis = InitAxis(pt)
    End If
End Function
Private Function InitAxis(ByVal pt As part) As AxisSystem
    Dim axiss As AxisSystems: Set axiss = pt.AxisSystems
    Dim ax As Variant: Set ax = axiss.Add()
    ax.OriginType = catAxisSystemOriginByCoordinates
    ax.PutOrigin Array(0#, 0#, 0#)
    ax.XAxisType = catAxisSystemAxisByCoordinates
    ax.PutXAxis Array(1#, 0#, 0#)
    ax.YAxisType = catAxisSystemAxisByCoordinates
    ax.PutYAxis Array(0#, 1#, 0#)
    ax.IsCurrent = True
    pt.Update
    Set InitAxis = ax
End Function
Private Function InitPartDoc(ByVal prod As Product) As PartDocument
    Dim belongProd As Product
    If prod.Products.count < 1 Then
        Set belongProd = prod.Parent.Parent
    Else
        Set belongProd = prod
    End If
    Dim newProd As Product
    Set newProd = belongProd.Products.AddNewComponent("Part", "")
    ' 使用安全名称与时间戳避免与装配体中已有PartNumber冲突，导致Method PartNumber of object Product failed
    Dim basePN As String
    On Error Resume Next
    basePN = KCL.ReplaceSpcChar(prod.partNumber)
    If basePN = "" Then basePN = KCL.ReplaceSpcChar(prod.Name)
    If basePN = "" Then basePN = "Assy"
    Dim targetPN As String
    targetPN = "Mini_box_" & basePN
    Err.Clear
    newProd.partNumber = targetPN
    If Err.Number <> 0 Then
        Err.Clear
        newProd.partNumber = targetPN & "_" & Format(Now, "hhnnss")
    End If
    On Error GoTo 0
    Set InitPartDoc = newProd.ReferenceProduct.Parent
End Function
Private Function GetBodies(ByVal prod As Product) As Collection
    Set GetBodies = Nothing
    Dim sel As Selection
    Set sel = CATIA.ActiveDocument.Selection
    CATIA.HSOSynchronized = False
    sel.Clear
    sel.Add prod
    sel.Search "CATPrtSearch.BodyFeature.Visibility=Shown,sel"
    ' 先暂存搜索到的所有可见 Body 及其所属选区父级实例（LeafProduct）
    Dim rawBodies As New Collection
    Dim leafProds As New Collection
    Dim i As Long
    Dim selElem As SelectedElement
    Dim bdy As body
    For i = 1 To sel.Count2
        Set selElem = sel.Item2(i)
        Set bdy = selElem.Value
        If bdy.shapes.count > 0 And bdy.Name <> MINBODYNAME Then
            rawBodies.Add bdy
            leafProds.Add selElem.LeafProduct
        End If
    Next i
    sel.Clear
    ' 逐级向上检查每个 Body 所属的 Product/Part 实例树是否被隐藏
    Dim lst As New Collection
    For i = 1 To rawBodies.count
        If Not IsProductTreeHidden(leafProds(i), prod, sel) Then
            lst.Add rawBodies(i)
        End If
    Next i
    sel.Clear
    CATIA.HSOSynchronized = True
    If lst.count < 1 Then
        MsgBox "未找到任何可见的实体几何 (请检查零件或实体是否被隐藏)。", vbExclamation, "提示"
        Exit Function
    End If
    Set GetBodies = lst
End Function
' 检查从 leafProd 到 rootProd 路径上的所有 Product/Part 实例节点是否存在隐藏状态
Private Function IsProductTreeHidden( _
    ByVal leafProd As AnyObject, _
    ByVal rootProd As Product, _
    ByVal sel As Selection) As Boolean
    IsProductTreeHidden = False
    If leafProd Is Nothing Then Exit Function
    Dim curr As AnyObject
    Set curr = leafProd
    Dim showState As CatVisPropertyShow
    On Error Resume Next
    Do While Not curr Is Nothing
        If TypeName(curr) = "Product" Then
            sel.Clear
            sel.Add curr
            showState = catVisPropertyShowAttr
            sel.VisProperties.GetShow showState
            If showState = catVisPropertyNoShowAttr Then
                IsProductTreeHidden = True
                sel.Clear
                Exit Function
            End If
            ' 到达目标根节点即停止继续向上追溯
            If curr Is rootProd Then Exit Do
        End If
        If curr Is curr.Parent Then Exit Do
        If TypeName(curr.Parent) = "Document" Or _
           TypeName(curr.Parent) = "ProductDocument" Or _
           TypeName(curr.Parent) = "PartDocument" Then Exit Do
        Set curr = curr.Parent
    Loop
    sel.Clear
    On Error GoTo 0
End Function
Private Function CreatePlane( _
    ByVal pt As part, _
    ByVal targetHB As HybridBody, _
    ByVal axRef As Reference, _
    ByVal A As Double, _
    ByVal b As Double, _
    ByVal c As Double) As HybridShapePlaneEquation
    Dim Fact As HybridShapeFactory
    Set Fact = pt.HybridShapeFactory
    Set CreatePlane = Fact.AddNewPlaneEquation(A, b, c, dynaExtrum)
    If Not axRef Is Nothing Then
        CreatePlane.RefAxisSystem = axRef
    End If
    targetHB.AppendHybridShape CreatePlane
    pt.UpdateObject CreatePlane
End Function
Private Function GetAxisPlaneRefs(ByVal ax As AxisSystem) As Variant
    Dim pt As part
    Set pt = KCL.GetParent_Of_T(ax, "Part")
    Dim PlaneRef(2) As Reference
    Dim i As Long
    For i = 0 To UBound(PlaneRef)
        Set PlaneRef(i) = pt.CreateReferenceFromBRepName(GetAxisPlaneBrepName(ax, i), ax)
    Next i
    GetAxisPlaneRefs = PlaneRef
End Function
Private Function GetAxisPlaneBrepName(ByVal ax As AxisSystem, ByVal planeNo As Long) As String
    Dim intName As String
    intName = ax.GetItem("ModelElement").internalName
    GetAxisPlaneBrepName = _
        "RSur:(Face:(Brp:(" + intName + ";" + CStr(planeNo + 1) + ");None:();Cf11:());" + _
        "WithPermanentBody;WithoutBuildError;WithSelectingFeatureSupport;MFBRepVersion_CXR15)"
End Function
Private Function InitSketch( _
    ByVal skts As Sketches, _
    ByVal supportRef As Reference, _
    ByVal ax As AxisSystem) As Sketch
    Dim skt As Sketch
    Set skt = skts.Add(supportRef)
    Set InitSketch = skt
    If ax Is Nothing Then Exit Function
    Dim axVar As Variant: Set axVar = ax
    Dim ori(2) As Variant
    axVar.GetOrigin ori
    Dim vecX(2) As Variant, vecY(2) As Variant
    axVar.GetVectors vecX, vecY
    Dim settingAbsData As Variant
    settingAbsData = KCL.JoinAry(ori, vecX)
    settingAbsData = KCL.JoinAry(settingAbsData, vecY)
    Dim sktVar As Variant: Set sktVar = skt
    sktVar.SetAbsoluteAxisData settingAbsData
End Function
Private Sub InitConstraint( _
    ByVal csts As Constraints, _
    ByVal cstType As CatConstraintType, _
    ByVal itm1 As AnyObject, _
    ByVal itm2 As AnyObject, _
    Optional ByVal dist As Double = -1)
    Dim pt As part
    Set pt = KCL.GetParent_Of_T(csts, "Part")
    Dim Cst As Constraint
    Set Cst = csts.AddBiEltCst( _
        cstType, _
        pt.CreateReferenceFromObject(itm1), _
        pt.CreateReferenceFromObject(itm2))
    Cst.Mode = catCstModeDrivingDimension
    If dist >= 0 Then
        Dim Leng As Length
        Set Leng = Cst.Dimension
        Leng.Value = dist
    End If
End Sub
Private Sub ChangeColor(ByVal itm As AnyObject)
    Dim doc As PartDocument
    Set doc = KCL.GetParent_Of_T(itm, "PartDocument")
    Dim sel As Selection
    Set sel = doc.Selection
    Dim vis As VisPropertySet
    Set vis = sel.VisProperties
    Dim prevHSO As Boolean: prevHSO = CATIA.HSOSynchronized
    CATIA.HSOSynchronized = True
    sel.Clear
    sel.Add itm
    vis.SetRealColor 128, 64, 64, 1
    vis.SetRealOpacity 128, 1
    vis.SetRealWidth 1, 1
    vis.SetRealLineType 4, 1
    sel.Clear
    CATIA.HSOSynchronized = prevHSO
End Sub
Private Function Dist2D_Ary2Ary(ByVal XY1 As Variant, ByVal XY2 As Variant) As Double
    Dist2D_Ary2Ary = Sqr((XY2(0) - XY1(0)) ^ 2 + (XY2(1) - XY1(1)) ^ 2)
End Function

