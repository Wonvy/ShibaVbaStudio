Option Explicit

' =============================================================================
' cls_ShibaTimer — 跨平台高精度计时与性能分析类（Windows & macOS 通用）
' 用法：
'   Dim t As New cls_ShibaTimer
'   t.StartTimer
'   ' ... 业务代码 ...
'   Debug.Print t.Summary("批量排版")
' =============================================================================

Private mStartSec As Double
Private mLapSec As Double
Private mRunning As Boolean

Private Sub Class_Initialize()
    StartTimer
End Sub

Public Sub StartTimer()
    mStartSec = Timer
    mLapSec = mStartSec
    mRunning = True
End Sub

Public Function ElapsedSeconds() As Double
    Dim nowSec As Double
    nowSec = Timer
    Dim diff As Double
    diff = nowSec - mStartSec
    ' 处理跨午夜 00:00 的 Timer 归零回绕
    If diff < 0# Then diff = diff + 86400#
    ElapsedSeconds = diff
End Function

Public Function ElapsedMs() As Double
    ElapsedMs = ElapsedSeconds() * 1000#
End Function

' 记录分段耗时并重置分段基准点
Public Function LapMs() As Double
    Dim nowSec As Double
    nowSec = Timer
    Dim diff As Double
    diff = nowSec - mLapSec
    If diff < 0# Then diff = diff + 86400#
    mLapSec = nowSec
    LapMs = diff * 1000#
End Function

Public Function Summary(Optional ByVal label As String = "Task") As String
    Summary = "[" & label & "] 耗时 " & Format$(ElapsedMs(), "0.00") & " ms"
End Function
