VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Frm_Menu 
   Caption         =   "UserForm1"
   ClientHeight    =   6855
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   4485
   OleObjectBlob   =   "Frm_Menu.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Frm_Menu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' ´°Ìå±ß¾à (ÉÏ, ÓÒ, ÏÂ, ×ó) ¡ª¡ª ½ô´ÕÇÒ×óÓÒ¶Ô³Æ
Private FrmMargin As Variant
Private Const adj_F_H As Single = 3
Private Const adj_M_W As Single = 3
Private Const adj_M_H As Single = 3

' ¶àÒ³±êÇ©³ß´ç
Private Const Tab_W As Single = 34
Private Const Tab_H As Single = 20
Private Const Tab_frontsize As Single = 9.5

' °´Å¥³ß´ç
Private Const Btn_W As Single = 76
Private Const Btn_H As Single = 20
Private Const BTN_frontsize As Single = 9.5
Private Const Btn_gap_Hrz = 1.5

' ±êÇ©³ß´ç
Private Const lb_W As Single = 62
Private Const lb_H As Single = 13
Private Const lb_frontsize As Single = 9.5
Private Const itl As String = "¹«ÖÚºÅ:¼üÅÌÔì³µÊÖ"

Private mBtns As Object
Private WithEvents prdObserver As Cls_PDM
Attribute prdObserver.VB_VarHelpID = -1
Private WithEvents lblProductInfo As MSForms.Label
Attribute lblProductInfo.VB_VarHelpID = -1
Private WithEvents lblAuthor As MSForms.Label
Attribute lblAuthor.VB_VarHelpID = -1
Private WithEvents MPgs As MSForms.MultiPage
Attribute MPgs.VB_VarHelpID = -1

Private Const mdlname As String = "Frm_Menu"

Public Sub Set_FormInfo(ByVal InfoLst As Object, _
                        ByVal PageMap As Object, _
                        ByVal formTitle As String, _
                        ByVal CloseType As Boolean)
    Set prdObserver = PDM
    FrmMargin = Array(3, 3, 3, 3)

    Set MPgs = Me.Controls.Add("Forms.MultiPage.1", "MPgs", True)
    Dim Pgs As Pages: Set Pgs = MPgs.Pages
    Pgs.Clear

    Dim key As Long, KeyStr As Variant, Pg As Page, pName As String
    Dim BtnInfos As Object, info As Variant
    Dim Btns As Object: Set Btns = KCL.Initlst()
    Dim btn As MSForms.CommandButton
    Dim BtnEvt As Cls_allBTNEVT

    For Each KeyStr In InfoLst
        key = CLng(KeyStr)
        If PageMap.Exists(key) Then
            pName = PageMap(key)
            Set Pg = Get_Page(Pgs, pName)
            Set BtnInfos = InfoLst(KeyStr)
            For Each info In BtnInfos
                Set btn = Init_Button(Pg.Controls, key, info)
                Set BtnEvt = New Cls_allBTNEVT
                BtnEvt.set_ButtonEvent btn, info, Me, CloseType
                Btns.Add BtnEvt
            Next
        End If
    Next

    Set mBtns = Btns
    Set_MPage MPgs
    Set_FormHeight MPgs, formTitle
    Set lblProductInfo = getNewLbl(Me)
    Set lblAuthor = getMeinfo(Me)
    UpdateProductInfo
End Sub

Private Sub Set_FormHeight(ByVal MPgs As MultiPage, ByVal cap As String)
    With Me
        Dim requiredInsideHeight As Single
        Dim requiredInsideWidth As Single
        requiredInsideHeight = MPgs.Top + MPgs.Height + lb_H + FrmMargin(2) + adj_F_H
        requiredInsideWidth = MPgs.Left + MPgs.Width '+ FrmMargin(1)
        .Height = requiredInsideHeight + (.Height - .InsideHeight)
        .Width = requiredInsideWidth + (.Width - .InsideWidth)
        .Caption = cap
    End With
End Sub

Private Function getNewLbl(ByVal mFrm As Object) As MSForms.Label
    Dim mLbl As MSForms.Label
    Set mLbl = mFrm.Controls.Add("Forms.Label.1", "lblProductInfo", True)
    With mLbl
        .Top = FrmMargin(0)
        .Height = lb_H * 2
        .Left = MPgs.Left
        .Width = MPgs.Width
        .BackColor = vbGreen
        .Font.Size = lb_frontsize
        .TextAlign = fmTextAlignCenter
        .SpecialEffect = fmSpecialEffectBump
        .WordWrap = True
        .AutoSize = False
    End With
    Set getNewLbl = mLbl
End Function

Private Function getMeinfo(ByVal mFrm As Object) As MSForms.Label
    Dim mLbl As MSForms.Label
    Set mLbl = mFrm.Controls.Add("Forms.Label.1", "lblAuthor", True)
    With mLbl
        .Caption = itl
        .Top = MPgs.Top + MPgs.Height + FrmMargin(2)
        .Height = lb_H
        .Left = MPgs.Left
        .Width = MPgs.Width
        .Font.Size = lb_frontsize
        .Font.Underline = True
        .ForeColor = vbBlue
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
        .TextAlign = fmTextAlignCenter
        .WordWrap = False
        .AutoSize = False
    End With
    Set getMeinfo = mLbl
End Function

Private Sub Set_MPage(ByVal MPgs As MultiPage)
    MPgs.Width = Tab_W + Btn_W + FrmMargin(3) + adj_M_W
    With MPgs
        .Top = lb_H * 2 + 2 * FrmMargin(0) + 1
        .Left = FrmMargin(3)
        .TabFixedHeight = Tab_H
        .TabFixedWidth = Tab_W
        .Font.Size = Tab_frontsize
        .MultiRow = True
        .Style = fmTabStyleButtons
        .TabOrientation = fmTabOrientationLeft
    End With

    Dim MaxBtnCnt As Long: MaxBtnCnt = 0
    Dim BtnCnt As Long, Pg As Page
    For Each Pg In MPgs.Pages
        BtnCnt = Pg.Controls.count
        If BtnCnt > MaxBtnCnt Then MaxBtnCnt = BtnCnt
    Next
    If MaxBtnCnt < 1 Then MaxBtnCnt = 1
    MPgs.Height = FrmMargin(0) + (Btn_H * MaxBtnCnt) + FrmMargin(2) + adj_M_H
End Sub

Private Function Init_Button(ByVal Ctls As Controls, _
                             ByVal idx As Long, _
                             ByVal BtnInfo As Variant) As MSForms.CommandButton
    Dim btn As MSForms.CommandButton
    Set btn = Ctls.Add("Forms.CommandButton.1", CStr(idx), True)
    Dim Pty As Variant
    For Each Pty In BtnInfo.keys
        Try_SetProperty btn, CStr(Pty), BtnInfo.item(Pty)
    Next
    With btn
        .Top = (Ctls.count - 1) * Btn_H
        .Height = Btn_H
        .Left = Btn_gap_Hrz
        .Width = Btn_W
        .Font.Size = BTN_frontsize
    End With
    Set Init_Button = btn
End Function

Private Sub Try_SetProperty(ByVal ctrl As Object, _
                            ByVal PptyName As String, _
                            ByVal Value As Variant)
    On Error Resume Next
    Err.Number = 0
    Dim tmp As Variant: tmp = CallByName(ctrl, PptyName, VbGet)
    If Err.Number <> 0 Then Exit Sub

    Select Case TypeName(tmp)
        Case "Empty": Exit Sub
        Case "Long": Value = CLng(Value)
        Case "Boolean": Value = CBool(Value)
        Case "Currency": Value = CCur(Value)
    End Select
    If Err.Number <> 0 Then Exit Sub

    CallByName ctrl, PptyName, VbLet, Value
    On Error GoTo 0
End Sub

Private Function Get_Page(ByVal Pgs As Pages, ByVal Name As String) As Page
    Dim Pg As Page
    On Error Resume Next
    Set Pg = Pgs.item(Name)
    On Error GoTo 0
    If Pg Is Nothing Then
        Set Pg = Pgs.Add(Name, Name, Pgs.count)
    End If
    Set Get_Page = Pg
End Function

Private Sub prdObserver_ProductChanged()
    UpdateProductInfo
End Sub

Private Sub UpdateProductInfo()
    Dim msg As String, mcolor As Long
    mcolor = vbRed
    msg = "²Ù×÷²úÆ·´ýÑ¡Ôñ"
    If Not prdObserver Is Nothing Then
        If Not prdObserver.CurrentProduct Is Nothing Then
            msg = prdObserver.CurrentProduct.partNumber & "´ýÐÞ¸Ä"
            mcolor = vbGreen
        End If
    End If
    lblProductInfo.Caption = msg
    lblProductInfo.BackColor = mcolor
End Sub

Private Sub UserForm_Click()
    toMP
End Sub

Private Sub lblAuthor_Click()
    toMP
End Sub

Private Sub lblProductInfo_Click()
    toMP
End Sub

Private Sub MPgs_MouseDown(ByVal index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    If X > Tab_W - 32 Then toMP
End Sub


