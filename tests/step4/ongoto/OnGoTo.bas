Attribute VB_Name = "OnGoTo"
Option Explicit
' Step 4: On ... GoTo and On ... GoSub (01-language.md). Every check prints "ok name" or "FAIL name".

Private Fails As Long

Sub Main(): Console.Show
    Dim s As String, i As Long
    For i = 0 To 6
        s = s & Pick(i)
    Next
    Chk "goto", s, "-ABCD--"
    Chk "byte", Pick(CByte(2)), "B"
    Chk "boolean false", Pick(False), "-"
    Chk "integer", Pick(CInt(3)), "C"
    Chk "longlong", Pick(CLngLng(4)), "D"
    Chk "string", PickText("2"), "B"
    Chk "expression", Pick(1 + 2), "C"
    Chk "255 goes on", Pick(255), "-"
    Chk "256 error 5", PickErr(256), "5"
    Chk "-1 error 5", PickErr(-1), "5"
    Chk "true error 5", PickErr(True), "5"
    Chk "40000 error 6", PickErr(40000), "6"
    Chk "-40000 error 6", PickErr(-40000), "6"
    Chk "text error 13", PickTextErr("x"), "13"
    s = ""
    For i = 0 To 4
        s = s & PickSub(i) & " "
    Next
    Chk "gosub", s, "[] [a] [b] [a] [] "
    Chk "same label twice", Twice(2) & Twice(3), "XY"
    Chk "line numbers", Lines(2), "20"
    Chk "nested on gosub", NestedSub(), "1(2)3"
    Chk "error then resume next", ResumeNext(), "after 5"
    Chk "types in the on", Direct(), "B C - 5 D 6 "
    Console.WriteLine "fails " & Fails
End Sub

Sub Chk(ByVal Name As String, ByVal Got As String, ByVal Want As String)
    If Got = Want Then
        Console.WriteLine "ok " & Name
    Else
        Console.WriteLine "FAIL " & Name & ": got [" & Got & "] want [" & Want & "]"
        Fails = Fails + 1
    End If
End Sub

Function Pick(ByVal n As Long) As String
    On n GoTo A, B, C, D
    Pick = "-"
    Exit Function
A:  Pick = "A": Exit Function
B:  Pick = "B": Exit Function
C:  Pick = "C": Exit Function
D:  Pick = "D"
End Function

Function PickText(ByVal t As String) As String
    On t GoTo A, B
    PickText = "-"
    Exit Function
A:  PickText = "A": Exit Function
B:  PickText = "B"
End Function

Function PickErr(ByVal n As Long) As String
    On Error GoTo Bad
    On n GoTo A
    PickErr = "went on"
    Exit Function
A:  PickErr = "A"
    Exit Function
Bad:
    PickErr = Err.Number
End Function

Function PickTextErr(ByVal t As String) As String
    On Error GoTo Bad
    On t GoTo A
    PickTextErr = "went on"
    Exit Function
A:  PickTextErr = "A"
    Exit Function
Bad:
    PickTextErr = Err.Number
End Function

Function PickSub(ByVal n As Long) As String
    Dim s As String
    s = "["
    On n GoSub One, Two, One
    PickSub = s & "]"
    Exit Function
One:
    s = s & "a"
    Return
Two:
    s = s & "b"
    Return
End Function

Function Twice(ByVal n As Long) As String
    On n GoTo X, X, Y
X:  Twice = "X": Exit Function
Y:  Twice = "Y"
End Function

Function Lines(ByVal n As Long) As String
    On n GoTo 10, 20
    Exit Function
10  Lines = "10": Exit Function
20  Lines = "20"
End Function

Function NestedSub() As String
    Dim s As String
    s = "1"
    On 1 GoSub Outer
    NestedSub = s & "3"
    Exit Function
Outer:
    s = s & "("
    On 2 GoSub Nope, Inner
    s = s & ")"
    Return
Inner:
    s = s & "2"
    Return
Nope:
    s = s & "?"
    Return
End Function

Function ResumeNext() As String
    Dim n As Long
    On Error Resume Next
    n = -3
    On n GoSub Nowhere
    ResumeNext = "after " & Err.Number
    Exit Function
Nowhere:
    ResumeNext = "wrong"
    Return
End Function

' The value of each type straight in the On (no conversion before it).
Function Direct() As String
    Dim b As Byte, i As Integer, f As Boolean, t As Boolean, ll As LongLong, big As LongLong, s As String
    b = 2: i = 3: t = True: ll = 4: big = 1048576: big = big * big
    On Error GoTo Bad
    On b GoTo A, B, C, D
Back1:
    On i GoTo A, B, C, D
Back2:
    On f GoTo A, B, C, D
    s = s & "- "
    On t GoTo A, B, C, D
Back3:
    On ll GoTo A, B, C, D
Back4:
    On big GoTo A, B, C, D
Done:
    Direct = s
    Exit Function
A:  s = s & "A ": Resume Done
B:  s = s & "B ": GoTo Back1
C:  s = s & "C ": GoTo Back2
D:  s = s & "D ": GoTo Back4
Bad:
    s = s & Err.Number & " "
    If Err.Number = 5 Then Resume Back3 Else Resume Done
End Function
