Private WithEvents pWb As Workbook
Private Const mdlname As String = "Cls_WsEvt"
Public Sub Init(wbInstance)
    Set pWb = wbInstance
End Sub
Private Sub pWb_BeforeClose(Cancel As Boolean)
    ' 清除实例并释放对象
    Set gws = Nothing
    Set gwb = Nothing
     DoEvents
   Set xlApp = Nothing
    Exit Sub
End Sub
