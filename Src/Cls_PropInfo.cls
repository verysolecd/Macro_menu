VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Cls_PropInfo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public pn As String        ' 零件号
Public nom As String       ' 英文名称
Public def As String       ' 中文名称
Public inst As String      ' 实例名
Public mat As String       ' 材料
Public dens As String      ' 密度
Public thk As String       ' 厚度
Public xlrow_rv As Long    ' Excel行号

' ---- 辅助：是否为空字段 ----
Private Const mdlname As String = "Cls_PropInfo"
Public Function IsEmptyAll() As Boolean
    IsEmptyAll = (pn = "" And nom = "" And def = "" And inst = "" And _
                  mat = "" And dens = 0 And thk = 0)
End Function

