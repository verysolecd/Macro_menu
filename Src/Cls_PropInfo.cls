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

Public PN As String        ' 零件号
Public Nom As String       ' 英文名称
Public Def As String       ' 中文名称
Public Inst As String      ' 实例名
Public Mat As String       ' 材料
Public Dens As String      ' 密度
Public Thk As String       ' 厚度
Public ExcelRow As Long    ' Excel行号

' ---- 辅助：是否为空字段 ----
Public Function IsEmptyAll() As Boolean
    IsEmptyAll = (PN = "" And Nom = "" And Def = "" And Inst = "" And _
                  Mat = "" And Dens = 0 And Thk = 0)
End Function

