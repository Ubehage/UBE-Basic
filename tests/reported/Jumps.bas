Option Console
Option Explicit
Type T
    a As Long
End Type
Sub Bad(ByVal n As Long)
    If n = 2 Then Err.Raise 5
    Console.WriteLine "item " & n
End Sub
Sub EachArr()
    Dim v As Variant, x As Variant
    x = Array(1, 2, 3)
    For Each v In x
        On Error GoTo h
        Bad v
NextOne:
    Next
    Console.WriteLine "done"
    Exit Sub
h:
    Console.WriteLine "handler " & Err.Number
    Resume NextOne
End Sub
Sub EachColl()
    Dim v As Variant, c As New Collection
    c.Add 1: c.Add 2: c.Add 3
    On Error GoTo h
    For Each v In c
        Bad v
NextOne:
    Next
    Console.WriteLine "done"
    Exit Sub
h:
    Resume NextOne
End Sub
Sub ForTyped()
    Dim i As Long, c As New Collection, vv As Variant
    On Error GoTo h
    For i = 1 To 3
        Bad i
NextOne:
    Next
    For vv = 1 To 3
        Bad vv
NextTwo:
    Next
    With c
        .Add 1
        Bad 2
Cont:
        .Add 2
        Console.WriteLine .Count
    End With
    Exit Sub
h:
    If c.Count = 1 Then Resume Cont
    If i > 3 Then Resume NextTwo
    Resume NextOne
End Sub
Sub WithType()
    Dim q As T
    On Error GoTo h
    With q
        .a = 4
        Bad 2
Cont:
        .a = .a + 1
        Console.WriteLine .a
    End With
    Exit Sub
h:  Resume Cont
End Sub
Sub GoOut()
    Dim v As Variant, i As Long
    For Each v In Array(1, 2, 3)
        If v = 2 Then GoTo fix
        Console.WriteLine "v" & v
back:
    Next
    For i = 1 To 3
        If i = 2 Then GoTo fix2
        Console.WriteLine "i" & i
back2:
    Next
    Exit Sub
fix:  Console.WriteLine "fixed": GoTo back
fix2:  Console.WriteLine "fixed2": GoTo back2
End Sub
Sub Never(ByVal k As Long)
    Dim i As Long, v As Variant, c As New Collection, w As Variant, x() As Long
    On Error GoTo h
    c.Add 1
    If k = 1 Then GoTo a
    If k = 2 Then GoTo b
    If k = 3 Then GoTo d
    If k = 4 Then GoTo e
    If k = 5 Then GoTo f
    For i = 1 To 2
a:  Console.WriteLine "a"
    Next
    For Each v In c
b:  Console.WriteLine "b"
    Next
    With c
d:    Console.WriteLine .Count
    End With
    For w = 1 To 2
e:  Console.WriteLine "e"
    Next
    ReDim x(1)
    For Each v In x
f:  Console.WriteLine "f"
    Next
    If k = 6 Then k = 7: GoTo b
    ReDim x(5)
    Exit Sub
h:
    Console.WriteLine k & ": " & Err.Number & " " & Err.Description
End Sub
Sub Main()
    Dim k As Long
    Console.Show
    Call EachArr: EachColl: ForTyped: WithType: GoOut
    For k = 1 To 6: Never k: Next
End Sub
