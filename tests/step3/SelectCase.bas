Attribute VB_Name = "SelectCase"
Option Explicit
' Select Case: every item form, String and whole-number tests, evaluation order, errors.

Private Trace As String

Sub Main(): Console.Show
    TestNumbers
    TestStrings
    TestOrder
    TestResumeNext
    TestHandler
    TestNesting
    TestObject
    TestLeak
End Sub

Function Kind(ByVal n As Long) As String
    Select Case n
    Case 0
        Kind = "zero"
    Case 1, 2, 3
        Kind = "small"
    Case 4 To 9, 11
        Kind = "digit-or-11"
    Case Is < 0
        Kind = "negative"
    Case < 100, Is = 1000
        Kind = "under-100-or-1000"
    Case Else
        Kind = "big"
    End Select
End Function

Sub TestNumbers()
    Dim n As Long, b As Byte, s As String
    For n = -2 To 12
        s = s & n & ":" & Kind(n) & " "
    Next
    Console.WriteLine s
    Console.WriteLine "50:" & Kind(50) & " 1000:" & Kind(1000) & " 999:" & Kind(999) & " 100:" & Kind(100)
    ' no Case matches and there is no Case Else
    Select Case 7
    Case 1: Console.WriteLine "wrong"
    End Select
    Console.WriteLine "after a Select without a match"
    ' a Byte test compared with values a Byte cannot hold
    b = 200
    Select Case b
    Case -56: Console.WriteLine "wrong: -56"
    Case 300: Console.WriteLine "wrong: 300"
    Case 200: Console.WriteLine "Byte 200 matched"
    End Select
    ' LongLong
    Select Case 5000000000^
    Case Is > 4000000000^: Console.WriteLine "LongLong above 4e9"
    End Select
    ' Select Case True
    n = 42
    Select Case True
    Case n < 10: Console.WriteLine "wrong"
    Case n > 40 And n < 50: Console.WriteLine "True: 40s"
    Case Else: Console.WriteLine "wrong"
    End Select
    ' only Case Else, and no Case at all
    Select Case n
    Case Else
        Console.WriteLine "only Case Else"
    End Select
    Select Case n
    End Select
    Console.WriteLine "empty Select done"
End Sub

Function Word(ByVal s As String) As String
    Select Case s
    Case ""
        Word = "empty"
    Case "apple", "pear"
        Word = "fruit"
    Case "a" To "m"
        Word = "a-m"
    Case Is >= "x"
        Word = "x-or-later"
    Case Else
        Word = "other"
    End Select
End Function

Sub TestStrings()
    Console.WriteLine Word("") & " " & Word("apple") & " " & Word("pear") & " " & Word("banana") & " " & _
        Word("m") & " " & Word("ma") & " " & Word("x") & " " & Word("zebra") & " " & Word("Apple") & " " & Word("q")
    Dim part As String
    part = "ab"
    Select Case part & "c"
    Case "abc": Console.WriteLine "concatenated test matched"
    End Select
End Sub

Function V(ByVal Name As String, ByVal Value As Long) As Long
    Trace = Trace & Name
    V = Value
End Function

Function T() As Long
    Trace = Trace & "T"
    T = 2
End Function

Sub TestOrder()
    ' VB6 measured: only a and b are worked out, and the first Case runs
    Trace = ""
    Select Case T()
    Case V("a", 1), V("b", 2), V("c", 3)
        Trace = Trace & "|first"
    Case V("d", 2)
        Trace = Trace & "|second"
    End Select
    Console.WriteLine "order: " & Trace
    Trace = ""
    Select Case T()
    Case V("a", 5) To V("b", 9)
        Trace = Trace & "|range"
    Case V("c", 1) To V("d", 3)
        Trace = Trace & "|second range"
    End Select
    Console.WriteLine "range order: " & Trace
End Sub

Function Fails() As Long
    Fails = 1 \ 0
End Function

Sub TestResumeNext()
    Dim z As Long
    On Error Resume Next
    ' a failing test runs Case Else, without working out any item
    Trace = ""
    Select Case Fails()
    Case V("a", 0)
        Console.WriteLine "wrong: a"
    Case Else
        Console.WriteLine "failing test: Case Else, Err " & Err.Number & ", items worked out [" & Trace & "]"
    End Select
    Err.Clear
    ' without Case Else: on after End Select
    Select Case Fails()
    Case 0
        Console.WriteLine "wrong: 0"
    End Select
    Console.WriteLine "failing test, no Case Else: after End Select, Err " & Err.Number
    Err.Clear
    ' a failing item counts as not matching; the next items are tried
    Trace = ""
    Select Case 3
    Case V("a", 1), 1 \ z, V("b", 3)
        Console.WriteLine "failing item skipped: matched b, Err " & Err.Number & " [" & Trace & "]"
    Case Else
        Console.WriteLine "wrong: Case Else"
    End Select
    Err.Clear
    Select Case 3
    Case 1 \ z
        Console.WriteLine "wrong: failing item"
    Case 3
        Console.WriteLine "failing last item of a Case: next Case matched"
    End Select
    Err.Clear
    ' an error inside a Case body goes on in that body, then past End Select
    Select Case 1
    Case 1
        z = 1 \ z
        Console.WriteLine "body goes on after its error, Err " & Err.Number
    Case 2
        Console.WriteLine "wrong: next Case"
    End Select
    Console.WriteLine "after End Select"
    Err.Clear
    Select Case 1
    Case 1
        z = 1 \ z
    Case 2
        Console.WriteLine "wrong: error on the last line of a body ran the next Case"
    End Select
    Console.WriteLine "last-line error: after End Select, Err " & Err.Number
End Sub

Sub TestHandler()
    Dim z As Long, n As Long
    On Error GoTo H
    Select Case Fails()
    Case 0
        Console.WriteLine "wrong"
    Case Else
        Console.WriteLine "handler, Resume Next: Case Else"
    End Select
    Select Case 2
    Case 1 \ z, 2
        Console.WriteLine "handler, Resume Next: item skipped, n = " & n
    End Select
    Exit Sub
H:
    n = n + 1
    Resume Next
End Sub

Sub TestNesting()
    Dim i As Long, j As Long, s As String
    For i = 1 To 3
        Select Case i
        Case 1
            For j = 1 To 3
                Select Case j
                Case 2: Exit For
                Case Else: s = s & "j" & j & " "
                End Select
            Next
        Case 2
            s = s & "two "
            Do
                Select Case "x"
                Case "x": Exit Do
                End Select
                s = s & "wrong "
            Loop
        Case 3
            Select Case i
            Case 3: s = s & "three"
            End Select
            GoTo Done
        End Select
    Next
Done:
    Console.WriteLine "nested: " & s
End Sub

Sub TestObject()
    Dim c As New Cell
    c.Value = 7
    Select Case c
    Case 6: Console.WriteLine "wrong"
    Case 7: Console.WriteLine "object test uses its default member"
    End Select
    Select Case 7
    Case c: Console.WriteLine "object item uses its default member"
    End Select
End Sub

Sub TestLeak()
    ' a String test left by Exit For is freed when the Select runs again
    Dim i As Long, k As Long
    For i = 1 To 200000
        For k = 1 To 2
            Select Case "value " & i
            Case "value 1": k = k
            Case Else: Exit For
            End Select
        Next
    Next
    Console.WriteLine "leak loop done"
End Sub
