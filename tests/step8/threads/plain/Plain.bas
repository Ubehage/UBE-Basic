Attribute VB_Name = "PlainMain"
' Servers that have one class and nothing else, not even a Main: a thread per object, two in turn, one.
Option Explicit
Private mGood As Long, mWrong As Long

Private Sub Check(ByVal Server As String, ByVal Expected As String)
    Dim o(1 To 4) As Object, i As Long, s As String
    For i = 1 To 4: Set o(i) = CreateObject(Server & ".Tiny"): Next
    For i = 1 To 4: s = s & o(i).Bump: Next
    If s = Expected Then mGood = mGood + 1 Else mWrong = mWrong + 1: Console.WriteLine "WRONG " & Server & ": " & s & ", not " & Expected
    s = o(1).Counted & o(1).Counted & o(2).Counted
    If s = "121" Then mGood = mGood + 1 Else mWrong = mWrong + 1: Console.WriteLine "WRONG " & Server & " Static: " & s
End Sub

Sub Main()
    Console.Show
    Check "TinyEach", "1111"
    Check "TinyTwo", "1122"
    Check "TinyOne", "1234"
    Console.WriteLine mGood & " good, " & mWrong & " wrong"
End Sub
