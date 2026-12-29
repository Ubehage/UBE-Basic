Attribute VB_Name = "FileUse"
' Files in UBE itself: what VB6 does not have or does another way (vb6-lang/13-files.md). FileFns has what both do. It works in
' the folder "fileuse" in the current one and removes it. Run with "mem" it goes on for 8 seconds, to watch the memory.
Option Explicit

Private Type Point
    X As LongLong
    Name As String
    Tag As String * 4
    Parts() As Double
End Type

Private Type Big
    N(1 To 3) As LongLong
    D As Decimal
End Type

Private Passed As Long, Failed As Long
Private Const DIR1 As String = "fileuse/"

Private Sub Check(ByVal What As String, ByVal Ok As Boolean)
    If Ok Then Passed = Passed + 1 Else Failed = Failed + 1: Console.WriteLine "FAILED: " & What
End Sub

Private Sub Same(ByVal What As String, ByVal Got As String, ByVal Want As String)
    Check What & ": " & Got & " instead of " & Want, Got = Want
End Sub

' The bytes of a file as hex.
Private Function Bytes(ByVal Path As String) As String
    Dim b() As Byte, f As Integer, k As Long
    f = FreeFile
    Open Path For Binary Access Read As #f
    If LOF(f) > 0 Then
        ReDim b(0 To LOF(f) - 1)
        Get #f, , b
        For k = 0 To UBound(b)
            Bytes = Bytes & Right$("0" & Hex$(b(k)), 2)
        Next
    End If
    Close #f
End Function

Private Sub PutBytes(ByVal Path As String, ParamArray Items() As Variant)
    Dim k As Long, b As Byte
    Open Path For Output As #50: Close #50
    Open Path For Binary As #50
    For k = 0 To UBound(Items)
        b = Items(k)
        Put #50, , b
    Next
    Close #50
End Sub

Private Sub TestUtf8()
    Dim p As String, s As String, t As String, smile As String, v As Variant
    p = DIR1 & "u.txt"
    smile = ChrW$(&HD83D) & ChrW$(&HDE00)
    s = "a" & ChrW$(233) & ChrW$(8364) & smile & "z"
    Open p For Output As #1
    Print #1, s
    Write #1, s
    Close #1
    Same "utf-8", Bytes(p), "61C3A9E282ACF09F98807A0D0A" & "2261C3A9E282ACF09F98807A220D0A"
    Open p For Input As #1
    Line Input #1, t: Check "line of utf-8", t = s
    Input #1, t: Check "input of utf-8", t = s
    Check "end", EOF(1)
    Seek #1, 1
    t = Input(3, #1): Check "3 characters", t = Left$(s, 3)
    t = Input$(1, 1): Check "half a character", t = Left$(smile, 1)
    t = Input(2, #1): Check "the other half", t = Right$(smile, 1) & "z"
    Seek #1, 2
    t = InputB(2, #1): Check "bytes", LenB(t) = 2 And t = ChrW$(&HA9C3)
    Seek #1, 1
    Line Input #1, v: Check "line in a Variant", v = s And VarType(v) = vbString
    Close #1
    ' half a character alone cannot be written
    Open p For Output As #1: Print #1, "x"; Left$(smile, 1); "y";: Close #1
    Same "half written", Bytes(p), "78EFBFBD" & "79"
    ' a mark at the start; bytes that are no UTF-8
    PutBytes p, 239, 187, 191, 65, 13, 10, 239, 187, 191, 66
    Open p For Input As #1
    Line Input #1, t: Same "after the mark", t, "A"
    Line Input #1, t: Check "a mark elsewhere", t = ChrW$(&HFEFF) & "B"
    Close #1
    PutBytes p, 65, 233, 66, 128, 67, 195, 13, 68, 10, 69, 195
    Open p For Input As #1
    Line Input #1, t: Check "ansi", t = "A" & ChrW$(233) & "B" & ChrW$(8364) & "C" & ChrW$(195)
    Line Input #1, t: Same "line ends LF", t, "D"
    Line Input #1, t: Check "ansi at the end", t = "E" & ChrW$(195)
    Check "end", EOF(1)
    Close #1
End Sub

Private Sub TestLong()
    Dim p As String, s As String, t As String, k As Long, n As Long
    p = DIR1 & "long.txt"
    s = String$(100000, "x") & ChrW$(228) & String$(70000, "y")
    Open p For Output As #1
    Print #1, s
    For k = 1 To 5000: Print #1, k; "line " & k: Next
    Print #1, "last";
    Close #1
    Open p For Input As #1
    Line Input #1, t: Check "a long line", t = s
    Do Until EOF(1)
        n = n + 1
        Line Input #1, t
        If n <= 5000 Then
            If t <> " " & n & " line " & n Then Check "line " & n & " " & t, False
        End If
    Loop
    Check "lines", n = 5001 And t = "last"
    Close #1
    Open p For Input As #1
    t = Input(LOF(1) - 1, 1): Check "all of a file", Left$(t, Len(s)) = s And Right$(t, 4) = "last"
    Close #1
End Sub

Private Sub TestRecords()
    Dim p As String, a As Point, b As Point, g As Big, h As Big, n As LongLong, m As LongLong, v As Variant, w As Variant, d As Decimal, e As Decimal
    Dim arr() As Variant, brr() As Variant, big1() As LongLong, big2() As LongLong, k As Long, s As String
    p = DIR1 & "rec.bin"
    If Dir(p) <> "" Then Kill p
    Open p For Random As #1 Len = 200
    a.X = 5000000000^: a.Name = "n" & ChrW$(8364): a.Tag = "ab"
    ReDim a.Parts(-1 To 2): a.Parts(-1) = 1.5: a.Parts(2) = -2
    Put #1, 3, a
    Get #1, 3, b
    Check "a Type", b.X = a.X And b.Name = a.Name And b.Tag = "ab  " And LBound(b.Parts) = -1 And UBound(b.Parts) = 2
    Check "its array", b.Parts(-1) = 1.5 And b.Parts(2) = -2 And b.Parts(0) = 0
    Check "place", Seek(1) = 4 And Loc(1) = 3
    Get #1, 1, b
    Check "an empty record", b.X = 0 And b.Name = "" And Asc(b.Tag) = 0
    n = 0
    On Error Resume Next
    n = UBound(b.Parts)
    Check "an array without elements", Err.Number = 9
    On Error GoTo 0
    Close #1
    Open p For Binary As #1
    n = -9000000000^: d = CDec("12345678901234567890.12345"): g.N(2) = 7: g.D = -d
    Put #1, 1, n: Put #1, , d: Put #1, , g
    Check "place in bytes", Seek(1) = 1 + 8 + 16 + 24 + 16
    Get #1, 1, m: Get #1, , e: Get #1, , h
    Check "LongLong and Decimal", m = n And e = d And h.N(2) = 7 And h.D = -d
    v = Array(1, "two", 3.5, Null, Array(4, 5), CDec("0.1"), 7000000000^)
    Put #1, 1, v
    Get #1, 1, w
    Check "a Variant with an array", w(0) = 1 And w(1) = "two" And w(2) = 3.5 And IsNull(w(3)) And w(4)(1) = 5 And w(5) = CDec("0.1") And w(6) = 7000000000^
    ReDim big1(1 To 100000)
    For k = 1 To 100000: big1(k) = k * 3^: Next
    Put #1, 1, big1
    ReDim big2(1 To 100000)
    Get #1, 1, big2
    Check "a large array", big2(1) = 3 And big2(99999) = 299997 And LOF(1) = 800000
    s = String$(70000, "q")
    v = s
    Put #1, 1, v
    Get #1, 1, w
    Check "a long text in a Variant", w = s
    Close #1
End Sub

Private Sub TestLarge()
    Dim p As String, b As Byte
    p = DIR1 & "large.bin"
    Open p For Binary As #1
    b = 9
    Put #1, 4300000001^, b
    Check "LOF past 4 GB", LOF(1) = 4300000001^ And Seek(1) = 4300000002^ And Loc(1) = 4300000001^
    b = 0
    Get #1, 4300000001^, b
    Check "Get past 4 GB", b = 9
    Close #1
    Check "FileLen past 4 GB", FileLen(p) = 4300000001^
    Kill p
End Sub

Private Sub TestInput()
    Dim p As String, b As Boolean, d As Date, x As Variant, y As Variant, i As Integer, e As Decimal, c As Currency, z As LongLong, s As String, o As Boolean
    p = DIR1 & "in.txt"
    Open p For Output As #1
    Write #1, True, #1/2/2003 4:05:06 PM#, Null, CVErr(7), "say ""hi""", 9000000000^, CDec("1.10"), 12.5@
    Print #1, "true,False,1,2003-04-05 06:07:08,12:30,5e3,&HFF,#12/31/1999 1:02 AM#"
    Close #1
    Open p For Input As #1
    Input #1, b, d, x, y, s, z, e, c
    Check "written values", b And d = #1/2/2003 4:05:06 PM# And IsNull(x) And IsError(y) And s = "say ""hi""" And z = 9000000000^ And e = CDec("1.1") And c = 12.5
    Input #1, b, o, x, d
    Check "true, False, 1 and a date", b And Not o And x = 1 And d = #4/5/2003 6:07:08 AM#
    Input #1, d, x, i, y
    Check "a time, 5e3, &HFF and a date", d = #12:30:00 PM# And x = 5000 And VarType(x) = vbDouble And i = 255 And y = #12/31/1999 1:02:00 AM#
    Close #1
    ' a field that fails: the ones before it are there
    Open p For Output As #1: Print #1, "1,99999,3": Close #1
    Open p For Input As #1
    i = 0: z = 5
    Dim j As Integer
    On Error Resume Next
    Input #1, i, j, z
    Check "too large", Err.Number = 6 And i = 1 And j = 0 And z = 5
    On Error GoTo 0
    Close #1
End Sub

Private Sub TestPrintFails()
    Dim p As String, v As Variant
    p = DIR1 & "f.txt"
    Open p For Output As #1
    Set v = Nothing
    On Error Resume Next
    Print #1, "a"; v
    Check "Nothing", Err.Number = 91
    On Error GoTo 0
    Print #1, "b"
    Close #1
    Same "nothing of the statement that failed", Bytes(p), "620D0A"
End Sub

' Fields and items of every kind, right and wrong ones.
Private Sub FileFieldErrors()
    Dim s As String, v As Variant, d As Date, k As Long, w As Variant, i As Integer, a() As String, n As Long
    Open DIR1 & "m.txt" For Output As #1
    v = "v""x"
    For k = 1 To 300
        Print #1, "a" & k; v; k / 8; CDec(k); #1/2/2003#; Null; CVErr(4); True
        Write #1, "a" & k, v, -1 / 8, CDec(k), #1/2/2003#, Null, CVErr(4), True, UCase$("b" & k)
    Next
    Close #1
    Open DIR1 & "m.txt" For Input As #1
    On Error Resume Next
    Do Until EOF(1)
        Input #1, v, w, s, v, d
        Input #1, i
        n = n + 1
    Loop
    s = Input(5, 1)
    Line Input #1, s
    Close #1
    Open DIR1 & "m.txt" For Random As #1 Len = 20
    ReDim a(1 To 3): a(1) = "abc": a(3) = "d"
    v = a
    Put #1, 1, v: Get #1, 1, w: Put #1, 1, a: Get #1, 1, a
    Put #1, 1, String$(30, "x")
    v = Array(1, "zz", 3)
    Put #1, 1, v: Get #1, 1, v
    Close #1
End Sub

Private Sub TestFlush()
    Dim p As String
    p = DIR1 & "fl.txt"
    Open p For Output As #1
    Open DIR1 & "fl2.txt" For Output As #2
    Print #1, "abc";: Print #2, "de";
    Check "in the buffer", FileLen(p) = 0
    Flush #1
    Check "after Flush #1", FileLen(p) = 3 And FileLen(DIR1 & "fl2.txt") = 0
    Flush
    Check "after Flush", FileLen(DIR1 & "fl2.txt") = 2
    Check "the system's handle", FileAttr(1, 2) <> 0
    Reset
    Check "after Reset", FreeFile = 1
End Sub

Private Sub Worker(ByVal Id As Long)
    Dim k As Long, f As Integer, s As String
    For k = 1 To 500
        Print #9, "thread " & Id & " line " & k; Tab(30); "end"
    Next
    ' its own Dir
    s = Dir(DIR1 & "t" & Id & "*")
    If s <> "t" & Id & ".x" Then Err.Raise 5, , "Dir gave " & s
End Sub

Private Sub TestThreads()
    Dim t(1 To 6) As Thread, k As Long, s As String, n As Long, bad As Long, p As String
    p = DIR1 & "th.txt"
    For k = 1 To 6: Open DIR1 & "t" & k & ".x" For Output As #1: Close #1: Next
    Open p For Output As #9
    For k = 1 To 6: Set t(k) = CallNew Worker(k): Next
    For k = 1 To 6: t(k).Wait: Next
    Close #9
    Open p For Input As #9
    Do Until EOF(9)
        Line Input #9, s
        n = n + 1
        If Len(s) <> 32 Or Left$(s, 7) <> "thread " Or Right$(s, 3) <> "end" Then bad = bad + 1
    Loop
    Close #9
    Check "lines of 6 threads: " & n & ", " & bad & " broken", n = 3000 And bad = 0
End Sub

Private Function Listed(ByVal Pattern As String, Optional ByVal Attributes As Long) As String
    Dim s As String
    s = Dir(Pattern, Attributes)
    Do While s <> ""
        Listed = Listed & s & " "
        s = Dir
    Loop
End Function

Private Sub TestFolders()
    Dim k As Long, p As String, here As String
    p = DIR1 & "d/"
    MkDir DIR1 & "d"
    For k = 3 To 1 Step -1: Open p & "F" & k & ".Txt" For Output As #1: Close #1: Next
    Open p & "x." & ChrW$(1071) For Output As #1: Close #1
    MkDir p & "sub"
    Same "sorted", Listed(p & "*.txt"), "F1.Txt F2.Txt F3.Txt "
    Same "one name", Listed(p & "F2.Txt"), "F2.Txt "
    Check "a name of Unicode", Dir(p & "x.*") = "x." & ChrW$(1071)
    Same "?", Listed(p & "?1.*"), "F1.Txt "
    Check "folders", InStr(Listed(p & "*", vbDirectory), "sub ") > 0
    Name p & "F1.Txt" As p & "G1.Txt"
    Same "renamed", Listed(p & "?1*"), "G1.Txt "
    FileCopy p & "G1.Txt", p & "G2.Txt"
    Kill p & "*.txt"
    Same "killed", Listed(p & "*.t*"), ""
    here = CurDir
    ChDir p
    Check "the current folder", LCase$(Right$(CurDir, 9)) Like "fileuse?d" And Dir("x.*") <> ""
    ChDir here
    Check "and back", CurDir = here
    Kill p & "x.*"
    RmDir p & "sub": RmDir DIR1 & "d"
    Same "gone", Dir(DIR1 & "d", vbDirectory), ""
End Sub

' Close: at the start of a line is the statement, not a label (as in VB6); so are Do: and Return:.
Private Sub TestColons()
    Dim k As Long
    Open DIR1 & "c.txt" For Output As #1
    Do: k = k + 1
    Loop Until k = 3
    Check "Do:", k = 3
    GoSub Part
    Check "Return:", k = 9
Close: Check "Close:", FreeFile = 1
    Exit Sub
Part: k = 9
Return: k = 10
End Sub

Private Sub CleanUp()
    Reset
    On Error Resume Next
    Kill DIR1 & "*"
    Kill DIR1 & "d/*"
    RmDir DIR1 & "d/sub"
    RmDir DIR1 & "d"
    RmDir "fileuse"
End Sub

Sub Main(): Console.Show
    If Command$ = "end" Then
        ' what waits is written when the program ends, also with End
        Open "atend.txt" For Output As #1
        Print #1, "written at the end"
        End
    ElseIf Command$ = "error" Then
        Open "aterror.txt" For Output As #1
        Print #1, "written before the message"
        Error 5
    End If
    CleanUp
    MkDir "fileuse"
    TestUtf8
    TestLong
    TestRecords
    TestLarge
    TestInput
    TestPrintFails
    TestFlush
    TestThreads
    TestFolders
    TestColons
    If Trim$(Command$) = "mem" Then
        Dim t0 As Double, k As Long
        t0 = Timer
        Do While Timer - t0 < 8 And Timer >= t0
            TestUtf8
            TestRecords
            TestInput
            For k = 1 To 50: TestPrintFails: Next
            TestFlush
            TestFolders
            FileFieldErrors
        Loop
    End If
    CleanUp
    Console.WriteLine Passed & " passed, " & Failed & " failed"
End Sub
