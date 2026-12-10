Private mdict
Private Const mdlname As String = "A0TEST"
Sub test()
Set refPrd = CATIA.ActiveDocument.Product
      Set mdict = KCL.InitDic(vbTextCompare)
GetPnUidDict refPrd
KCL.showdict mdict
End Sub
Function GetPnUidDict(refPrd) As Object
        pn = Trim$(refPrd.partNumber)
    If pn <> "" And Not mdict.Exists(pn) Then
        docName = refPrd.Parent.Name
        If docName = "" Then docName = "UnsavedDoc"
        mdict.Add pn, docName & "|" & pn
    End If
    For Each child In refPrd.Products
        GetPnUidDict child
    Next
    Set GetPnUidDict = mdict
End Function
