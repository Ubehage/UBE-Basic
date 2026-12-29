Attribute VB_Name = "FixLeak"
Option Explicit
' Memory: String * n read, assigned, given ByRef (written back), kept in arrays and Types, many times.

Private Type FRec
    F As String * 4
    S As String
End Type

Sub Main(): Console.Show
    Dim i As Long, rounds As Long, f As String * 8, u As FRec, u2 As FRec, a() As String * 3, n As Long
#If LONGRUN Then
    rounds = 1000000
#Else
    rounds = 100000
#End If
    For i = 1 To rounds
        f = "round " & i
        n = n + Len(f & "x")
        SetIt f
        u.F = f: u.S = f
        u2 = u
        SetIt u2.F
        ReDim a(1 To 3)
        a(2) = u2.F
        SetIt a(2)
        LSet f = a(2): RSet f = u.S
        Mid(f, 2) = "zz"
        On Error Resume Next
        SetFail f
        Err.Clear
        On Error GoTo 0
    Next
    Console.WriteLine "rounds " & rounds & " " & n & " [" & f & "] [" & a(2) & "]"
End Sub

Sub SetIt(S As String)
    S = S & " and more"
End Sub

Sub SetFail(S As String)
    S = "fail"
    Error 5
End Sub
