Attribute VB_Name = "WithMain"
Option Explicit
' Step 4: With (01-language.md "With"). A Type variable, member and element (its array locked), a
' Type that is a value, objects (held until End With, or until the procedure ends after a jump out),
' nesting, the leading dot in arguments and statements, GoTo inside, Exit For, and a With that is
' not set (error 91). Every check prints "ok name" or "FAIL name: got [..] want [..]".

Private Type Inner
    V As Long
    Tag As String
End Type

Private Type Rec
    A As Long
    S As String
    In As Inner
    Fix(1 To 3) As Integer
    Dyn() As Long
    Obj As Counter
End Type

Private Fails As Long
Private Recs() As Rec
Private Calls As Long

Sub Main(): Console.Show
    TestTypes
    TestElement
    TestValue
    TestObjects
    TestLeave
    Console.WriteLine "after leave"
    TestFlow
    TestNotSet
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

Function Pair(ByVal X As Long, ByVal Y As String) As String
    Pair = X & "/" & Y
End Function

Sub TestTypes()
    Dim r As Rec, r2 As Rec
    With r
        .A = 1
        .S = "one"
        . A = .A + 5               ' a space may follow the dot
        .Fix(2) = 7
        ReDim .Dyn(1 To 4)
        .Dyn(4) = 44
        Set .Obj = New Counter
        .Obj.Name = "inrec"
        With .In
            .V = 9
            .Tag = "in"
        End With
        Chk "args", Pair(.A, .S), "6/one"
        Chk "nested", .In.V & .In.Tag, "9in"
        Chk "fixed member", .Fix(2) + .Fix(1), "7"
        Chk "dynamic member", UBound(.Dyn) & " " & .Dyn(4), "4 44"
        .Obj.Add 3
        Chk "object member", .Obj.Total, "3"
        r2.A = 20
        r = r2                     ' a whole copy: the With sees it (VB6, measured)
        Chk "sees changes", .A & "[" & .S & "]", "20[]"
    End With
    Chk "after", r.A, "20"
End Sub

Sub TestElement()
    ReDim Recs(1 To 3)
    Recs(2).A = 5
    On Error Resume Next
    With Recs(2)
        .A = .A * 2
        ReDim Recs(1 To 10)        ' the array is locked: error 10
        Chk "locked", Err.Number & " " & UBound(Recs), "10 3"
        Err.Clear
    End With
    ReDim Preserve Recs(1 To 10)
    Chk "unlocked after", Err.Number & " " & UBound(Recs) & " " & Recs(2).A, "0 10 10"
    On Error GoTo 0
End Sub

Function MakeRec(ByVal V As Long) As Rec
    Calls = Calls + 1
    MakeRec.A = V
    MakeRec.S = "made" & V
End Function

Sub TestValue()
    With MakeRec(8)
        Chk "value once", .A & " " & .S & " " & Calls, "8 made8 1"
        .A = 9                     ' the With's own copy
        Chk "value copy", .A & " " & Calls, "9 1"
    End With
End Sub

Sub TestObjects()
    Dim c As Counter, i As Long
    With New Counter
        .Name = "new1"
        .Add 4
        .Add 5
        Chk "new", .Total, "9"
    End With
    Console.WriteLine "after new1"
    Set c = New Counter
    c.Name = "held"
    With c
        Set c = Nothing            ' the With still holds it
        .Add 2
        Chk "held", .Total & " " & (c Is Nothing), "2 True"
        Set .Child = New Counter
        .Child.Name = "child"
        With .Child
            .Add 7
        End With
        Chk "child", .Child.Total, "7"
    End With
    Console.WriteLine "after held"
    For i = 1 To 2
        With New Counter
            .Name = "loop" & i
        End With
    Next
    Console.WriteLine "after loop"
End Sub

' Left by Exit For and by GoTo: the object is held until the procedure ends (VB6, measured).
Sub TestLeave()
    Dim i As Long
    For i = 1 To 3
        With New Counter
            .Name = "exitfor"
            If i = 1 Then Exit For
        End With
    Next
    Console.WriteLine "after exit for"
    With New Counter
        .Name = "goto"
        GoTo Out
    End With
Out:
    Console.WriteLine "after goto"
End Sub

Sub TestFlow()
    Dim r As Rec, n As Long
    With r
Again:
        n = n + 1
        .A = .A + n
        If n < 3 Then GoTo Again
    End With
    Chk "goto inside", r.A, "6"
    Dim c As Counter
    Set c = New Counter
    c.Name = "flow"
    With c
        If .Total = 0 Then .Total = 50
        Select Case .Total
        Case 50: .Add 1
        End Select
        Do While .Total < 55
            .Add 2
        Loop
    End With
    Chk "in statements", c.Total, "55"
End Sub

Sub TestNotSet()
    On Error Resume Next
    With New BadInit               ' error 5: the With is not set
        Chk "init failed", Err.Number, "5"
        Err.Clear
        .X = 1
        Chk "not set", Err.Number, "91"
    End With
    Err.Clear
    Dim a() As Rec
    With a(1)                      ' no elements: error 9
        Chk "no element", Err.Number, "9"
        Err.Clear
        .A = 1
        Chk "udt not set", Err.Number, "91"
    End With
End Sub
