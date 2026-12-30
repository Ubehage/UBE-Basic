Attribute VB_Name = "Main1"
' Every control with today's look (Styles.ube) and with the classic one (Classic.ube): pictures (README.md).
' The argument is how many seconds the form stays.
Option Explicit
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal Ms As Long)

Sub Main()
    Dim t As Single
    Look.Show
    t = Timer
    Do While Timer < t + Val(Command$) And Forms.Count > 0: DoEvents: Sleep 10: Loop
    If Forms.Count > 0 Then Unload Look
End Sub
