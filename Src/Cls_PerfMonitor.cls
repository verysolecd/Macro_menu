VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Cls_PerfMonitor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

'
'独立性能诊断类（Cls_PerfMonitor.cls）：将分阶段计时、子层级缩进（如主阶段与子阶段）及耗时百分比报告功能封装为一个独立的通用类模块。
'需要做性能分析时，只需实例化 Dim pm As New Cls_PerfMonitor，调用 pm.AddStageTime 与 pm.BuildReport 即可复用。

Option Explicit

Private m_tStart As Double
Private m_StageOrder As Object
Private m_StageTime As Object
Private m_StageIndent As Object

Private Sub Class_Initialize()
    Set m_StageOrder = KCL.Initlst()
    Set m_StageTime = KCL.InitDic(vbTextCompare)
    Set m_StageIndent = KCL.InitDic(vbTextCompare)
    Reset
End Sub

' 重置并启动总计时器
Public Sub Reset()
    Set m_StageOrder = KCL.Initlst()
    Set m_StageTime = KCL.InitDic(vbTextCompare)
    Set m_StageIndent = KCL.InitDic(vbTextCompare)
    KCL.SW_Start
    m_tStart = KCL.SW_GetTime()
End Sub

' 获取当前高精度时间戳（秒）
Public Function NowSec() As Double
    NowSec = KCL.SW_GetTime()
End Function

' 记录或累加某个阶段的耗时（支持子阶段缩进层级 indentLevel = 0 或 1）
Public Sub AddStageTime(ByVal stageName As String, _
                        ByVal elapsedSec As Double, _
                        Optional ByVal indentLevel As Long = 0)
    If Not m_StageTime.Exists(stageName) Then
        m_StageOrder.Add stageName
        m_StageTime.Add stageName, elapsedSec
        m_StageIndent.Add stageName, indentLevel
    Else
        m_StageTime(stageName) = CDbl(m_StageTime(stageName)) + elapsedSec
    End If
End Sub

' 获取自 Reset 以来的总耗时（秒）
Public Function TotalElapsed() As Double
    TotalElapsed = KCL.SW_GetTime() - m_tStart
End Function

' 生成格式化的分阶段诊断报告文本
Public Function BuildReport(Optional ByVal itemCount As Long = 0, _
                            Optional ByVal unitLabel As String = "单点均耗") As String
    Dim tot As Double: tot = TotalElapsed()
    Dim sb As String: sb = "【分阶段耗时诊断】" & vbCrLf
    Dim i As Long
    Dim sName As String
    Dim sVal As Double
    Dim lvl As Long
    Dim prefix As String
    
    For i = 0 To m_StageOrder.count - 1
        sName = CStr(m_StageOrder(i))
        sVal = CDbl(m_StageTime(sName))
        lvl = CLng(m_StageIndent(sName))
        If lvl > 0 Then
            prefix = "     ├─ "
        Else
            prefix = "  " & (i + 1) & ". "
        End If
        sb = sb & prefix & sName & " : " & FormatTime(sVal, tot) & vbCrLf
    Next i
    
    sb = sb & "  ----------------------------------------" & vbCrLf
    sb = sb & "  总计耗时：" & Format$(tot, "0.000") & " 秒"
    If itemCount > 0 Then
        Dim avgMs As Double: avgMs = (tot * 1000#) / itemCount
        sb = sb & " (" & unitLabel & "：" & Format$(avgMs, "0.0") & " ms)"
    End If
    BuildReport = sb
End Function

Private Function FormatTime(ByVal secVal As Double, ByVal totalVal As Double) As String
    Dim pct As Double
    If totalVal > 0.000001 Then pct = (secVal / totalVal) * 100# Else pct = 0#
    FormatTime = Format$(secVal, "0.000") & " s (" & Format$(pct, "0.0") & "%)"
End Function

'计时器使用说明

'Sub Demo_LinearTask_Perf()
'    Dim pm As New Cls_PerfMonitor
'    Dim tStep As Double
'
'    ' --- 阶段 1：遍历装配树读取属性 ---
'    tStep = pm.NowSec()
'    ' [这里放遍历结构树读取零件属性的业务代码...]
'    pm.AddStageTime "读取装配树属性", pm.NowSec() - tStep
'
'    ' --- 阶段 2：数据去重与汇总计算 ---
'    tStep = pm.NowSec()
'    ' [这里放数量统计、属性格式化等内存计算代码...]
'    pm.AddStageTime "数据去重与汇总", pm.NowSec() - tStep
'
'    ' --- 阶段 3：写入 Excel 表格 ---
'    tStep = pm.NowSec()
'    ' [这里放批量写入 Excel 单元格与设置边框的代码...]
'    pm.AddStageTime "写入Excel报表", pm.NowSec() - tStep
'
'    ' 输出诊断报告（传入处理的零件总数 150，自动计算单件平均耗时）
'    MsgBox pm.BuildReport(150, "单件均耗"), vbInformation, "BOM 导出耗时分析"
'End Sub

Sub Demo_LoopWithSubStages_Perf()
    Dim pm As New Cls_PerfMonitor
    Dim tStep As Double, tSub As Double
    Dim i As Long, totalItems As Long
    
    ' 1. 初始化环境（主阶段，indentLevel 默认为 0）
    tStep = pm.NowSec()
    ' [加载模板或初始化工厂...]
    pm.AddStageTime "加载模板与初始化", pm.NowSec() - tStep
    
    ' 2. 批量循环处理 50 个目标集（同名阶段在循环内自动累加耗时）
    For i = 1 To 50
        tStep = pm.NowSec()
        
        ' 子阶段 A：拓扑搜索（indentLevel = 1，报告中显示为 ├─ 拓扑Search）
        tSub = pm.NowSec()
        ' [执行 Search 搜索顶点...]
        pm.AddStageTime "拓扑Search", pm.NowSec() - tSub, 1
        
        ' 子阶段 B：重建标准点（indentLevel = 1，报告中显示为 ├─ 重建标准点）
        tSub = pm.NowSec()
        ' [执行 AddNewPointCoord...]
        pm.AddStageTime "重建标准点", pm.NowSec() - tSub, 1
        
        ' 累加整个提取阶段总耗时
        pm.AddStageTime "提取点集总计", pm.NowSec() - tStep, 0
        totalItems = totalItems + 2
    Next i
    
    ' 3. 视图刷新收尾
    tStep = pm.NowSec()
    ' [执行 ActiveViewer.Update...]
    pm.AddStageTime "视图刷新收尾", pm.NowSec() - tStep
    
    ' 弹窗或直接输出到 VBE 立即窗口（Ctrl+G 查看）
    Debug.Print pm.BuildReport(totalItems, "单点均耗")
    MsgBox pm.BuildReport(totalItems, "单点均耗"), vbInformation, "批量处理耗时诊断"
End Sub

