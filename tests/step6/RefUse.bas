Attribute VB_Name = "RefUse"
Option Explicit
' ByRef Variants and ParamArray where VB6 differs or was not measured: default members through references, events,
' interfaces, threads, errors in the middle, and the memory.
Public Gone As Long
Private Good As Long, Bad As Long
Private mMade As New RefBox
Private mCount As Long
Private Type Rec
    N As Long
    S As String
    B As RefBox
    A() As Integer
End Type

Private Sub Check(ByVal Name As String, ByVal Ok As Boolean)
    If Ok Then
        Good = Good + 1
    Else
        Bad = Bad + 1
        Console.WriteLine "FAILED: " & Name
    End If
End Sub

Private Function Box(ByVal Text As String) As RefBox
    Set Box = New RefBox
    Box.Text = Text
End Function

Private Sub PutIn(V As Variant, ByVal X As Variant)
    V = X
End Sub

Private Sub PutSet(V As Variant, ByVal X As Variant)
    Set V = X
End Sub

Private Function Number(V As Variant, ByVal X As Variant) As Long
    On Error Resume Next
    V = X
    Number = Err.Number
End Function

Private Function NumberSet(V As Variant, ByVal X As Variant) As Long
    On Error Resume Next
    Set V = X
    NumberSet = Err.Number
End Function

Private Sub Members()
    Dim b As RefBox, v As Variant, o() As RefBox, m As RefMaker, r As Rec, t As RefHear
    Set b = Box("a")
    PutIn b, 12: Check "default Let", b.Text = "12"
    Check "its error", Number(b, "bad") = 1234 And b.Text = "12"
    Set b = Nothing: Check "of Nothing", Number(b, 1) = 91
    ' elements of a Variant's array of objects
    ReDim o(2): Set o(1) = Box("one"): v = o
    v(1) = "new": Check "v(1) = text", o(1).Text = "new"
    PutIn v(1), 5: Check "the same on", o(1).Text = "5"
    PutSet v(1), Box("two"): Check "Set into the copy", o(1).Text = "5"
    PutIn o(1), "six": Check "element", o(1).Text = "six"
    PutSet o(2), Box("made"): Check "Set an element", o(2).Text = "made"
    Set t = New RefHear
    Check "no default Let", Number(t, 1) = 438
    Check "another class", NumberSet(b, t) = 13 And b Is Nothing
    Check "not an object", NumberSet(b, 5) = 424
    Set b = Box("i"): Set m = b
    PutSet m, Box("other"): Check "an interface", Not m Is b
    Set r.B = Box("in"): PutIn r.B, "out": Check "a member", r.B.Text = "out"
    r.S = "s": PutIn r.S, 5.5: Check "a String member", r.S = "5.5"
    ReDim r.A(3): r.A(2) = 1: PutIn r.A(2), "44": Check "a member's element", r.A(2) = 44
    PutIn mMade, "module": Check "As New", mMade.Text = "module"
    Dim n(2) As New RefBox
    PutIn n(1), "fresh": Check "As New element", n(1).Text = "fresh"
    b.Double_ r.S: Check "a class's method", r.S = "5.55.5"
    Check "Rec", RecIn(r) = "Rec5"
End Sub

Private Function RecIn(V As Variant) As String
    Dim r As Rec
    r = V: r.N = 5: V = r
    r = V: RecIn = TypeName(V) & r.N
End Function

Private Sub Params()
    Dim b As RefBox, m As RefMaker, i As Integer, s As String, d As Double, v As Variant, k As Long
    Set b = Box("p"): Set m = b
    Check "Sum", b.Sum(1, 2.5, "3") = 6.5 And b.Sum() = 0
    Check "Fill", m.Fill(i, s, d, v) = 4 And i = 1 And s = "2" And d = 3 And v = 4
    b.Item = 5: Check "no arguments", b.Text = "-1:5"
    b.Item(s, 2) = "x": Check "arguments", b.Text = "1:x" And s = "at"
    b.Named = 5: Check "Optional, not given", b.Text = "7=5"
    b.Named(3) = 6: Check "Optional", b.Text = "3=6"
    Check "Deep", Deep(5, i, s) = "111112" And i = 6 And s = "at!"
    Check "Missing", Missing(1, , 3) = "FalseTrueFalse"
    Dim w As Variant: w = Array(1, 2)
    Swap w(0), w(1): Check "Swap elements", w(0) = 2 And w(1) = 1
    Dim l() As Long: ReDim l(1): l(0) = 7: l(1) = 9
    Swap l(0), l(1): Check "Swap Longs", l(0) = 9 And l(1) = 7
    Swap l(0), w(1): Check "Swap both", l(0) = 1 And w(1) = 9
    For k = 0 To 1: Bump l(k), l(1 - k): Next: Check "Bump", l(0) = 3 And l(1) = 9
    ' the last error wins, and what was done stays
    On Error Resume Next
    i = 1: s = "x"
    Bump i, s: Check "stopped at s", Err.Number = 13 And i = 2
    Err.Clear
    d = 8: d = b.Sum(Box("temp"), "text" & i, Oops())
    Check "error in an argument", d = 8 And Err.Number = 1000
End Sub

Private Function Oops() As Variant
    Err.Raise 1000
End Function

Private Function Missing(ParamArray P() As Variant) As String
    Dim k As Long
    For k = 0 To UBound(P): Missing = Missing & IsMissing(P(k)): Next
End Function

Private Sub Bump(ParamArray P() As Variant)
    Dim k As Long
    For k = 0 To UBound(P): P(k) = P(k) + 1: Next
End Sub

Private Sub Swap(A As Variant, B As Variant)
    Dim t As Variant
    t = A: A = B: B = t
End Sub

' The references go on through every call.
Private Function Deep(ByVal N As Long, V As Variant, ParamArray P() As Variant) As String
    If N = 0 Then
        V = V + 5: P(0) = P(0) & "!"
        Deep = V - 4
    Else
        Deep = "1" & Deep(N - 1, V, P(0))
    End If
End Function

Private Sub Loops()
    Dim i As Integer, s As String, v As Variant, b As Byte, n As Long, c As Currency
    Check "For downwards", Count(i, 5, 1, -2) = "5 3 1 " And i = -1
    Check "For in text", Count(s, 1, 3, 1) = "1 2 3 " And s = "4"
    Check "For in a Byte", Count(b, 250, 255, 2) = "250 252 254 " And b = 254
    Check "For down in a Byte", Count(b, 2, 0, -1) = "2 1 0 " And b = 0
    Check "For in a Currency", Count(c, 0, 1, 0.25) = "0 0.25 0.5 0.75 1 " And c = 1.25
    Check "For in a Variant", Count(v, 1, 2, 1) = "1 2 " And v = 3
    v = Array(3, 4)
    Check "For Each over a reference", Each(v) = "3 4 "
    Dim l(1 To 2) As Long: l(1) = 5: Check "over Longs", Each(l) = "5 0 "
End Sub

Private Function Count(V As Variant, ByVal First As Variant, ByVal Last As Variant, ByVal By As Variant) As String
    For V = First To Last Step By
        Count = Count & V & " "
        If Len(Count) > 60 Then Exit For
    Next
End Function

Private Function Each(V As Variant) As String
    Dim x As Variant
    For Each x In V: Each = Each & x & " ": Next
End Function

Private Sub Events()
    Dim b As RefBox, h As RefHear, g As RefHear, n As Integer
    Set b = Box("e"): Set h = New RefHear: Set g = New RefHear
    Set h.Box = b: Set g.Box = b
    n = 3: b.Tell n
    Check "both heard", (h.Heard & g.Heard) = "Integer3,5,x;Integer3,6,xy;" Or (g.Heard & h.Heard) = "Integer3,5,x;Integer3,6,xy;"
    Check "changed", b.Last = "7xyy3"
    ' WithEvents: a copy
    PutSet h.Box, Nothing: Check "a property is a copy", Not h.Box Is Nothing
End Sub

Private Function Adds(ByVal N As Long) As Long
    Dim k As Long, i As Long, s As String
    For k = 1 To N: Bump i, mCount: s = k: PutIn s, i: Next
    Adds = i
End Function

Private Sub Threads()
    Dim t(3) As Thread, k As Long, n As Long
    For k = 0 To 3: Set t(k) = CallNew Adds(5000): Next
    For k = 0 To 3: t(k).Wait: n = n + 1: Next
    Check "threads", n = 4
End Sub

Private Function Churn(ByVal N As Long) As Long
    Dim k As Long, v As Variant, s As String, b As RefBox, f As String * 4, r As Rec, l() As Long, i As Long, q As RefBox
    On Error Resume Next
    Set q = New RefBox
    For k = 1 To N
        i = k
        s = "text " & k: Set b = Box(s): v = Array(s, b, 3)
        Bump i, s, v
        Swap s, v(0): Swap v(1), v(2): PutIn b, "longer than it was " & k
        PutIn s, Null: PutIn f, "abcdef": PutSet b, Nothing
        ReDim l(3): Swap l(1), v: PutIn l, 5: PutIn l, l
        r.S = s: PutIn r, r: PutIn r, 5: PutIn v, r
        i = q.Sum(s, Box("x"), Oops(), "never")
        Bump s & "a", Array(1, s), r, (v)
        Err.Clear
    Next
End Function

Sub Main(): Console.Show
    Dim k As Long, n As Long
    Members
    Params
    Loops
    Events
    Threads
    Gone = 0
    n = 5
    If Command$ <> "" Then n = CLng(Command$)
    For k = 1 To n: Churn 1000: Next
    Check "every object went", Gone = n * 2001
    Console.WriteLine Good & " passed, " & Bad & " failed" & IIfText(Bad > 0, " " & Gone)
End Sub

Private Function IIfText(ByVal B As Boolean, ByVal T As String) As String
    If B Then IIfText = T
End Function
