Attribute VB_Name = "AP"
Option Explicit
Option Console
Sub Main()
    Dim i As Long, n As Long, bad As Long, a() As String
    MenuStart "out/api.txt", 0
    a = Split(Command$, " ")
    For i = Val(a(0)) To Val(a(1))
        n = n + 1
        If Not ApiRun(i) Then bad = bad + 1: If bad > 3 Then Exit For
    Next
    MenuBench.Say n & " compared, " & bad & " failed"
End Sub
