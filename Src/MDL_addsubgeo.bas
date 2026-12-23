Attribute VB_Name = "MDL_addsubgeo"
'{GP:4}
'{Ep:addsubgeo}
'{Caption:子几何集}
'{ControlTipText:创建一个子几何集}
'{BackColor: }

Private Const mdlname As String = "MDL_addsubgeo"
Sub CATmain()

addsubgeo
End Sub

Sub addsubgeo()
 'If Not CanExecute("Productdocument,PartDocument") Then Exit Sub
    On Error Resume Next
        Dim workPrtDoc: Set workPrtDoc = get_workPartDoc
        Dim oprt: Set oprt = Nothing: Set oprt = workPrtDoc.part
    Err.Clear
    On Error GoTo 0
    If oprt Is Nothing Then: MsgBox "No activated Part": Exit Sub
    Set igeo = Nothing
    Set colls = oprt.HybridBodies
    iType = TypeName(oprt.InWorkObject)
    If LCase(iType) = LCase("hybridbody") Then
        Set igeo = oprt.InWorkObject
        Set colls = igeo.HybridBodies
    End If
    Set og = colls.Add(): og.Name = "FA0"
    Set og = colls.Add(): og.Name = "FA0"
    On Error Resume Next
    If Not igeo Is Nothing Then oprt.InWorkObject = og.HybridBodies.Parent
        Error.Clear
    On Error Resume Next
End Sub
Private Function get_workPartDoc()  'in Assembly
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
