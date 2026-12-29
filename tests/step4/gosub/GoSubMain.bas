Attribute VB_Name = "GoSubMain"
Option Explicit
' Step 4: GoSub and Return (01-language.md "GoSub, Return"). Every check prints "ok name" or "FAIL name".

Private Type Box
    N As Long
End Type

Private Fails As Long
Private Trace As String

Sub Main(): Console.Show
    Chk "order", Order(), "a1b2c"
    Chk "nested", Nested(), "<(x)>"
    Chk "deep", Deep(100000), "100000 100000"
    Chk "loop", InLoop(), "1 2 3 "
    Chk "line numbers", Numbers(), "ab"
    Chk "single-line if", OneLine(), "yes"
    Chk "return without gosub", NoGoSub(), "3 Return without GoSub|after"
    Chk "handler in subroutine", HandlerInside(), "11 back"
    Chk "exit inside subroutine", ExitInside() & ExitInside(), "ee"
    Dim w As New Walker
    Chk "class", w.Walk(3) & " " & w.Walk(2), "...3 ..5"
    Chk "with", InWith(), "7 8"
    Chk "error after return points", ErrorOut(), "5 caught"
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

Function Order() As String
    Dim s As String
    s = "a"
    GoSub One
    s = s & "b"
    GoSub Two
    s = s & "c"
    Order = s
    Exit Function
One:
    s = s & "1"
    Return
Two:
    s = s & "2"
    Return
End Function

Function Nested() As String
    Dim s As String
    s = "<"
    GoSub Outer
    Nested = s & ">"
    Exit Function
Outer:
    s = s & "("
    GoSub Inner
    s = s & ")"
    Return
Inner:
    s = s & "x"
    Return
End Function

' GoSub into itself Count deep, then every Return: the list of return points has no fixed depth.
Function Deep(ByVal Count As Long) As String
    Dim depth As Long, back As Long
    GoSub Down
    Deep = depth & " " & back
    Exit Function
Down:
    depth = depth + 1
    If depth < Count Then GoSub Down
    back = back + 1
    Return
End Function

Function InLoop() As String
    Dim i As Long, s As String
    For i = 1 To 3
        GoSub Add
    Next
    InLoop = s
    Exit Function
Add:
    s = s & i & " "
    Return
End Function

Function Numbers() As String
    Dim s As String
10  GoSub 100
    s = s & "b"
    Numbers = s
    Exit Function
100 s = s & "a"
    Return
End Function

Function OneLine() As String
    Dim s As String, go As Boolean
    go = True
    If go Then GoSub Mark
    OneLine = s
    Exit Function
Mark:
    s = "yes"
    If go Then Return
    s = "no"
End Function

Function NoGoSub() As String
    Dim s As String
    On Error Resume Next
    Return
    s = Err.Number & " " & Err.Description & "|"
    NoGoSub = s & "after"
End Function

' An error inside the subroutine goes to the procedure's handler; Resume Next goes on inside the
' subroutine, and its Return still goes back.
Function HandlerInside() As String
    Dim s As String, z As Long
    On Error GoTo Bad
    GoSub Work
    HandlerInside = s & " back"
    Exit Function
Work:
    z = 1 \ z
    s = s & "1"
    Return
Bad:
    s = s & "1"
    Resume Next
End Function

' Exit Function while return points are left: they are freed, and the next call starts with none.
Function ExitInside() As String
    GoSub Leave
    ExitInside = "never"
    Exit Function
Leave:
    ExitInside = "e"
    Exit Function
End Function

Function InWith() As String
    Dim b As Box, s As String
    b.N = 6
    With b
        GoSub Bump
        s = .N
        GoSub Bump
        s = s & " " & .N
    End With
    InWith = s
    Exit Function
Bump:
    b.N = b.N + 1
    Return
End Function

Function ErrorOut() As String
    On Error GoTo Caught
    Fails2 5
    Exit Function
Caught:
    ErrorOut = Err.Number & " caught"
End Function

' An error leaves this procedure with return points on the list: they are freed on the way out.
Sub Fails2(ByVal Number As Long)
    GoSub A
    Exit Sub
A:
    GoSub B
    Return
B:
    Error Number
    Return
End Sub
