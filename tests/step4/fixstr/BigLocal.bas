Attribute VB_Name = "BigLocal"
Option Explicit
' Locals larger than 64 KB are kept on the heap (compiler/DESIGN.md "Fixed-length strings"): each of
' these would overflow a 1 MB stack. They are made zeroed, freed on every way out, and the memory stays
' flat over many calls.

Private Type Big
    A(1 To 300000) As Long
    S As String
End Type

Private Fails As Long
Private Done As Long

Sub Main(): Console.Show
    Dim i As Long, t As Thread, total As Long, rounds As Long
#If LONGRUN Then
    rounds = 5000
#Else
    rounds = 200
#End If
    Chk "deep", Deep(40), "40 1000000 1000000"
    Chk "Type local", TypeLocal(), "0 5 x"
    Chk "Function gives a large Type", CStr(MakeBig(7).A(300000)) & MakeBig(8).S, "7 8"
    For i = 1 To rounds
        total = total + Len(Deep(3))
        On Error Resume Next
        Fail
        If Err.Number = 5 Then total = total + 1
        Err.Clear
        On Error GoTo 0
    Next
    Chk "many calls", CStr(total), CStr(rounds * (Len("3 1000000 1000000") + 1))
    Set t = CallNew MakeBig(9)
    Chk "thread with a large Type result", CStr(t.Wait()) & " " & Done, "True 9"
    Console.WriteLine "fails " & Fails
End Sub

' n calls deep, each with 2 MB of its own: a String * 1000000.
Function Deep(ByVal N As Long) As String
    Dim f As String * 1000000
    If Left$(f, 1) <> ChrW(0) Then Deep = "not zeroed": Exit Function
    Mid(f, 1000000) = "z"
    If N > 1 Then
        Deep = Deep(N - 1)
        Deep = CStr(Val2(Deep) + 1) & Mid$(Deep, InStr(Deep, " "))
    Else
        Deep = "1 " & Len(f) & " " & InStr(f, "z")
    End If
End Function

Function Val2(ByVal S As String) As Long
    Val2 = CLng(Left$(S, InStr(S, " ") - 1))
End Function

Function TypeLocal() As String
    Dim b As Big
    TypeLocal = CStr(b.A(1))
    b.A(300000) = 5: b.S = "x"
    TypeLocal = TypeLocal & " " & b.A(300000) & " " & b.S
End Function

Function MakeBig(ByVal N As Long) As Big
    MakeBig.A(300000) = N
    MakeBig.S = " " & N
    Done = N
End Function

' An error leaves with a large local holding a String.
Sub Fail()
    Dim b As Big, f As String * 100000
    b.S = "held"
    f = b.S
    Error 5
End Sub

Sub Chk(ByVal Name As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then
        Console.WriteLine "ok " & Name
    Else
        Console.WriteLine "FAIL " & Name & ": got [" & Got & "] want [" & Want & "]"
        Fails = Fails + 1
    End If
End Sub
