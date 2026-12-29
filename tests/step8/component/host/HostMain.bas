Attribute VB_Name = "HostMain"
Option Explicit
Private mCount As Long, mWrong As Long

Public Sub Main()
    Console.Show
    HostForm.Show
End Sub

Public Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Wanted As Variant)
    mCount = mCount + 1
    If Got = Wanted Then Exit Sub
    mWrong = mWrong + 1
    Console.WriteLine "WRONG " & What & ": " & Got & " instead of " & Wanted
End Sub

Public Sub Done()
    Console.WriteLine mCount & " checks, " & mWrong & " wrong"
End Sub
