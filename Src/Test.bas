Attribute VB_Name = "Test"
Option Explicit

Sub ETST()

Dim oprt
Set oprt = KCL.selPrd("请选择产品", "Part")
Dim msg
Set msg = oprt.partNumber
End Sub
Public Sub BuildIcosahedronUDFTemplate()
    If CATIA.Documents.count = 0 Then
        MsgBox "请先新建或打开一个空白的 CATPart 零件文档！", vbExclamation, "提示"
        Exit Sub
    End If

    Dim prtDoc As PartDocument
    On Error Resume Next
    Set prtDoc = CATIA.ActiveDocument
    On Error GoTo 0
    If prtDoc Is Nothing Then
        MsgBox "当前激活文档不是零件文档（CATPart）！", vbExclamation, "提示"
        Exit Sub
    End If

    Dim prt As part: Set prt = prtDoc.part
    Dim hsf As HybridShapeFactory: Set hsf = prt.HybridShapeFactory
    Dim sf As ShapeFactory: Set sf = prt.ShapeFactory


       Dim rels As Object: Set rels = prt.Relations
    Dim params As Object: Set params = prt.Parameters

    ' 1. 创建主半径参数 weld_r (默认 3.5mm)
    Dim pWeldR As Object
    On Error Resume Next
    Set pWeldR = params.item("weld_r")
    On Error GoTo 0
    If pWeldR Is Nothing Then
        Set pWeldR = params.CreateDimension("weld_r", "LENGTH", 3.5)
    End If

    ' 2. 创建 UDF 几何图形集并设为当前工作对象
    Dim hb As HybridBody: Set hb = prt.HybridBodies.Add()
    hb.Name = "udf_spw3c"
    prt.InWorkObject = hb

    ' 3. 创建基准原点 ori (唯一外部输入参考)
    Dim ptOri As HybridShapePointCoord
    Set ptOri = hsf.AddNewPointCoord(0#, 0#, 0#)
    ptOri.Name = "ori"
    hb.AppendHybridShape ptOri

    ' 4. 创建过 ori 的 Z 方向旋转轴（用于 5 份环形阵列）
    Dim dirZ As HybridShapeDirection
    Set dirZ = hsf.AddNewDirectionByCoord(0#, 0#, 1#)
    Dim refOri As Reference: Set refOri = prt.CreateReferenceFromObject(ptOri)
    Dim axisZ As HybridShapeLinePtDir
    Set axisZ = hsf.AddNewLinePtDir(refOri, dirZ, -10#, 10#, False)
    axisZ.Name = "Axis_Z"
    hb.AppendHybridShape axisZ

    ' 5. 创建 5 个关键控制点，并用公式全参数化绑定 ori 坐标与 weld_r
    Dim pi As Double: pi = 4# * Atn(1#)
    Dim c72 As String: c72 = Replace(CStr(Round(Cos(72# * pi / 180#), 8)), ",", ".")
    Dim s72 As String: s72 = Replace(CStr(Round(Sin(72# * pi / 180#), 8)), ",", ".")
    Dim c36 As String: c36 = Replace(CStr(Round(Cos(36# * pi / 180#), 8)), ",", ".")
    Dim s36 As String: s36 = Replace(CStr(Round(Sin(36# * pi / 180#), 8)), ",", ".")

    ' 常量系数: 1/sqrt(5) = 0.4472135955, 2/sqrt(5) = 0.8944271910
    Dim kH As String: kH = "0.4472135955"
    Dim kR As String: kR = "0.8944271910"

    Dim ptTop: Set ptTop = CreateParamPoint(hsf, rels, params, hb, "P_top", "0mm", "0mm", "weld_r")
    Dim ptU1 As Object:  Set ptU1 = CreateParamPoint(hsf, rels, params, hb, "P_u1", kR & "*weld_r", "0mm", kH & "*weld_r")
    Dim ptU2 As Object:  Set ptU2 = CreateParamPoint(hsf, rels, params, hb, "P_u2", kR & "*" & c72 & "*weld_r", kR & "*" & s72 & "*weld_r", kH & "*weld_r")
    Dim ptD1 As Object:  Set ptD1 = CreateParamPoint(hsf, rels, params, hb, "P_d1", kR & "*" & c36 & "*weld_r", kR & "*" & s36 & "*weld_r", "-" & kH & "*weld_r")
    Dim ptD2 As Object:  Set ptD2 = CreateParamPoint(hsf, rels, params, hb, "P_d2", kR & "*" & c36 & "*weld_r", "-" & kR & "*" & s36 & "*weld_r", "-" & kH & "*weld_r")
    Dim ptBot As Object: Set ptBot = CreateParamPoint(hsf, rels, params, hb, "P_bot", "0mm", "0mm", "-weld_r")

    ' 6. 构建 4 个基础三角面（顶盖1 + 腰部2 + 底盖1）
    Dim fTop As Object:  Set fTop = CreateTriFill(prt, hsf, hb, "Tri_Top", ptTop, ptU1, ptU2)
    Dim fMid1 As Object: Set fMid1 = CreateTriFill(prt, hsf, hb, "Tri_Mid1", ptU1, ptU2, ptD1)
    Dim fMid2 As Object: Set fMid2 = CreateTriFill(prt, hsf, hb, "Tri_Mid2", ptU1, ptD1, ptD2)
    Dim fBot As Object:  Set fBot = CreateTriFill(prt, hsf, hb, "Tri_Bot", ptBot, ptD1, ptD2)

    ' 7. 合并为 1/5 基础扇区（4个面）
    Dim jSector As HybridShapeAssemble
    Set jSector = hsf.AddNewJoin(prt.CreateReferenceFromObject(fTop), prt.CreateReferenceFromObject(fMid1))
    jSector.AddElement prt.CreateReferenceFromObject(fMid2)
    jSector.AddElement prt.CreateReferenceFromObject(fBot)
    jSector.Name = "Sector_4Faces"
    hb.AppendHybridShape jSector

      ' 8. 绕 Z 轴旋转复制 4 次（每次增量 72°，与原扇区一起组成全部 20 个面）
    Dim refAxisZ As Object: Set refAxisZ = prt.CreateReferenceFromObject(axisZ)
    Dim refSector As Object: Set refSector = prt.CreateReferenceFromObject(jSector)

    Dim jAll As Object
    Dim rotIdx As Long, rotStep As Object
    For rotIdx = 1 To 4
        Set rotStep = hsf.AddNewRotate(refSector, refAxisZ, rotIdx * 72#)
        rotStep.Name = "Sector_Rot_" & rotIdx
        hb.AppendHybridShape rotStep

        If rotIdx = 1 Then
            Set jAll = hsf.AddNewJoin(refSector, prt.CreateReferenceFromObject(rotStep))
        Else
            jAll.AddElement prt.CreateReferenceFromObject(rotStep)
        End If
    Next rotIdx

    ' 9. 缝合为封闭曲面
    jAll.SetManifold True
    jAll.SetConnex True
    jAll.Name = "Closed_Icosahedron_Surf"
    hb.AppendHybridShape jAll

    prt.Update

    ' 10. 封闭曲面生成实体（存放在当前 PartBody 内）
    prt.InWorkObject = prt.MainBody
    Dim solidIco As CloseSurface
    Set solidIco = sf.AddNewCloseSurface(prt.CreateReferenceFromObject(jAll))
    solidIco.Name = "Solid_Icosahedron"

    prt.Update
    MsgBox "全参数化正二十面体（20面实体）创建完成！" & vbCrLf & _
           "下一步请手动点击 Insert -> Knowledge Templates -> User Feature：" & vbCrLf & _
           "1. 选中实体 Solid_Icosahedron（会自动带出唯一输入点 ori）" & vbCrLf & _
           "2. 在 Parameters 选项卡中发布 weld_r 参数" & vbCrLf & _
           "3. 将 UDF 命名为 spw3c 并保存即可！", vbInformation, "生成成功"
End Sub

' --- 辅助函数：通过 pt.X/Y/Z 与 GetNameToUseInRelation 100% 稳定绑定 weld_r 与 ori ---
Private Function CreateParamPoint(ByVal hsf As Object, _
                                  ByVal rels As Object, _
                                  ByVal params As Object, _
                                  ByVal hb As Object, _
                                  ByVal ptName As String, _
                                  ByVal dxFormula As String, _
                                  ByVal dyFormula As String, _
                                  ByVal dzFormula As String) As Object
    Dim pt As Object
    Set pt = hsf.AddNewPointCoord(0#, 0#, 0#)
    pt.Name = ptName
    hb.AppendHybridShape pt

    ' 1. 直接获取点对象的 X, Y, Z 坐标参数对象（绝不依赖 SubList 索引顺序）
    Dim pX As Object: Set pX = pt.X
    Dim pY As Object: Set pY = pt.Y
    Dim pZ As Object: Set pZ = pt.Z

    ' 2. 自动获取基准点 ori 在公式编辑器中的标准引用名称（如 `udf_spw3c\ori`）
    Dim ptOri As Object: Set ptOri = hb.HybridShapes.item("ori")
    Dim oriRefName As String
    oriRefName = params.GetNameToUseInRelation(ptOri)

    ' 3. 创建知识工程公式：ori坐标 + 含 weld_r 的偏置表达式
    rels.CreateFormula ptName & "_FX", "", pX, oriRefName & "->coord(1) + (" & dxFormula & ")"
    rels.CreateFormula ptName & "_FY", "", pY, oriRefName & "->coord(2) + (" & dyFormula & ")"
    rels.CreateFormula ptName & "_FZ", "", pZ, oriRefName & "->coord(3) + (" & dzFormula & ")"

    Set CreateParamPoint = pt
End Function


' --- 辅助函数：通过三点折线填充生成平面三角形（统一使用 Object 后期绑定） ---
Private Function CreateTriFill(ByVal prt As Object, _
                               ByVal hsf As Object, _
                               ByVal hb As Object, _
                               ByVal fillName As String, _
                               ByVal p1 As Object, _
                               ByVal p2 As Object, _
                               ByVal p3 As Object) As Object
    Dim poly As Object
    Set poly = hsf.AddNewPolyline()
    poly.InsertElement prt.CreateReferenceFromObject(p1), 1
    poly.InsertElement prt.CreateReferenceFromObject(p2), 2
    poly.InsertElement prt.CreateReferenceFromObject(p3), 3
    poly.Closure = True
    poly.Name = fillName & "_Wire"
    hb.AppendHybridShape poly

    Dim triFill As Object
    Set triFill = hsf.AddNewFill()
    triFill.AddBound prt.CreateReferenceFromObject(poly)
    triFill.Continuity = 0
    triFill.Name = fillName
    hb.AppendHybridShape triFill

    Set CreateTriFill = triFill
End Function



