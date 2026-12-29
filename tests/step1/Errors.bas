Option Console
' Step 1 of the compiler (compiler/DESIGN.md): errors, on several threads at once.

Function Main() As Long: Console.Show
    Dim i As Long
    Console.WriteLine "handler: " & TestHandler()
    Console.WriteLine "resume next: " & TestResumeNext()
    Console.WriteLine "resume: " & TestResumeSame()
    Console.WriteLine "resume label: " & TestResumeLabel()
    Console.WriteLine "failing test: " & TestFailingTest()
    Console.WriteLine "passed up: " & TestPassedUp()
    Console.WriteLine "own error: " & TestOwnError()
    Console.WriteLine "overflow: " & TestOverflow()
    Console.WriteLine "division: " & TestDivision()
    Console.WriteLine "strings: " & TestStrings()
    Console.WriteLine "goto 0: " & TestGotoZero()
    For i = 1 To 8
        CallNew Worker(i, "worker " & i)
    Next
    Main = 42
End Function

Function TestHandler() As String
    On Error GoTo Failed
    Error 13
    TestHandler = "not reached"
    Exit Function
Failed:
    TestHandler = Err.Number & " " & Err.Description
End Function

Function TestResumeNext() As String
    Dim x As Long, d As Long
    On Error Resume Next
    x = 7
    x = 1 \ d
    TestResumeNext = Err.Number & " x=" & x
End Function

Function TestResumeSame() As String
    Dim d As Long, r As Long, tries As Long
    On Error GoTo Failed
    r = 10 \ d
    TestResumeSame = "r=" & r & " tries=" & tries & " err=" & Err.Number
    Exit Function
Failed:
    tries = tries + 1
    d = 2
    Resume
End Function

Function TestResumeLabel() As String
    On Error GoTo Failed
    Error 9
    TestResumeLabel = "not reached"
    Exit Function
Failed:
    Resume Here
    TestResumeLabel = "not reached either"
    Exit Function
Here:
    TestResumeLabel = "here, err=" & Err.Number
End Function

Function Fails() As Long
    Err.Raise 5
End Function

' Under On Error Resume Next a failing test counts as False (owner, 2026-12-26).
Function TestFailingTest() As String
    Dim r As String, n As Long
    On Error Resume Next
    If Fails() > 0 Then
        r = "then"
    Else
        r = "else"
    End If
    Do While Fails() = 0
        r = r & " loop"
        Exit Do
    Loop
    n = 0
    Do
        n = n + 1
    Loop Until Fails() = 0 Or n > 5
    TestFailingTest = r & " n=" & n
End Function

Sub Level2()
    Dim s As String
    s = "a string that must be freed"
    Err.Raise 1000, "Level2", "custom text"
    Console.WriteLine "not reached"
End Sub

Sub Level1()
    Dim s As String
    s = "another"
    Level2
    Console.WriteLine "not reached"
End Sub

Function TestPassedUp() As String
    On Error GoTo Failed
    Level1
    Exit Function
Failed:
    TestPassedUp = Err.Number & " " & Err.Source & " " & Err.Description
End Function

' A new number always brings its own text (owner, 2026-12-26).
Function TestOwnError() As String
    On Error Resume Next
    Err.Raise 1001
    TestOwnError = Err.Number & " " & Err.Description & " / " & Err.Source
End Function

Function TestOverflow() As String
    Dim n As Integer, l As Long, q As LongLong, r As String
    On Error Resume Next
    q = 30000 * 30000
    r = "q=" & q
    n = 30000 + 30000
    r = r & " integer:" & Err.Number
    Err.Clear
    l = 2147483647
    l = l + 1
    r = r & " long:" & Err.Number & " l=" & l
    Err.Clear
    q = 9223372036854775807
    q = q + 1
    r = r & " longlong:" & Err.Number
    TestOverflow = r
End Function

Function TestDivision() As String
    Dim z As Long, r As String
    r = (7 \ 2) & " " & (-7 \ 2) & " " & (-7 Mod 3) & " " & (7 Mod -3)
    On Error Resume Next
    r = r & " " & (1 \ z)
    r = r & " err=" & Err.Number
    TestDivision = r
End Function

Function Pieces(ByVal Count As Long) As String
    Dim s As String, i As Long
    For i = 1 To Count
        s = s & i
        If i = 7 Then Err.Raise 77
    Next
    Pieces = s
End Function

' Strings made on the way to an error are freed; many rounds must not run out of memory or crash.
Function TestStrings() As String
    Dim i As Long, s As String, failCount As Long
    On Error GoTo Failed
    For i = 1 To 100000
        s = Pieces(10)
Back:
    Next
    TestStrings = "fails=" & failCount & " last=" & s
    Exit Function
Failed:
    failCount = failCount + 1
    Resume Back
End Function

Function TestGotoZero() As String
    On Error Resume Next
    Error 5
    On Error GoTo 0
    TestGotoZero = "err after On Error GoTo 0: " & Err.Number
End Function

' Err belongs to each thread: a thread always reads back its own error.
Function Check(ByVal Expected As Long) As Long
    On Error GoTo Failed
    Err.Raise Expected
    Exit Function
Failed:
    If Err.Number <> Expected Then Check = 1
End Function

Sub Worker(ByVal Id As Long, ByVal Name As String)
    Dim k As Long, wrong As Long
    For k = 1 To 20000
        wrong = wrong + Check(Id * 1000 + (k Mod 1000) + 1)
    Next
    Console.WriteLine Name & ": " & wrong & " wrong"
End Sub
