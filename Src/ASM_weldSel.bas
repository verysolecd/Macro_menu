Attribute VB_Name = "ASM_weldSel"
'{GP:3}
'{Ep:createWd}
'{Caption:焊接命名}
'{ControlTipText:选择被连接的元素后按零件号生成点焊几何图形集}
'{BackColor:}

Option Explicit

Private Const mdlname As String = "ASM_weldSel"

Sub createWd()
    Dim oDoc As Document, workPrtDoc As PartDocument, oprt As part, osel As Selection
    If Not KCL.existWkPrt(oDoc, workPrtDoc, oprt, osel) Then Exit Sub

    ' 1. 支持“先选后点”与“先点后选”两种操作方式
    If osel.count = 0 Then
        Set osel = KCL.Selectmulti("请选择被点焊对象 (支持2层或3层板件)")
        If osel Is Nothing Then Exit Sub
    End If

    ' 2. 提取去重后的被连接零件号
    Dim odict As Object: Set odict = KCL.InitDic(vbTextCompare)
    Dim i As Long, j As Long, itp As Object, oPn As String
    For i = 1 To osel.count
        Set itp = Nothing
        oPn = ""
        On Error Resume Next
        Set itp = osel.item(i).LeafProduct
        If Not itp Is Nothing Then
            oPn = Trim$(itp.ReferenceProduct.partNumber)
        End If
        Err.Clear
        On Error GoTo 0

        If oPn <> "" Then
            If Not odict.Exists(oPn) Then odict.Add oPn, 1
        End If
    Next i

    ' 3. 校验点焊层数（必须为 2 层或 3 层不同零件）
    If odict.count < 2 Or odict.count > 3 Then
        MsgBox "点焊层数错误（当前识别到 " & odict.count & " 个不同零件，仅支持 2~3 层焊接）。", vbExclamation, "提示"
        osel.Clear
        Exit Sub
    End If

    ' 4. 按零件号升序排列并生成标准点焊几何集名称
    Dim arrKeys As Variant: arrKeys = odict.keys
    Dim tmp As Variant
    For i = LBound(arrKeys) To UBound(arrKeys) - 1
        For j = i + 1 To UBound(arrKeys)
            If StrComp(CStr(arrKeys(i)), CStr(arrKeys(j)), vbTextCompare) > 0 Then
                tmp = arrKeys(i)
                arrKeys(i) = arrKeys(j)
                arrKeys(j) = tmp
            End If
        Next j
    Next i

    Dim wdGeoname As String
    wdGeoname = "pos_spotweld_" & Join(arrKeys, "--")

    ' 5. 防重复创建检查并自动激活为当前工作对象
    Dim colls As HybridBodies: Set colls = oprt.HybridBodies
    Dim og As HybridBody: Set og = Nothing
    On Error Resume Next
    Set og = colls.item(wdGeoname)
    Err.Clear
    oprt.Update
    
    On Error GoTo 0

    If Not og Is Nothing Then
        oprt.InWorkObject = og
        osel.Clear
        MsgBox "点焊几何集已存在，已自动激活为当前工作对象：" & vbCrLf & wdGeoname, vbInformation, "提示"
    Else
        Set og = colls.Add()
        og.Name = wdGeoname
        oprt.InWorkObject = og
        osel.Clear
        CATIA.StatusBar = "已创建并激活点焊几何集: " & wdGeoname
    End If
End Sub

