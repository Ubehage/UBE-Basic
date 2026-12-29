Attribute VB_Name = "ArrUse"
Option Explicit
' Arrays and Types in Variants, and For Each, in UBE beyond what VB6 can be compared with: Types, typed loop variables,
' every way out of a loop, the lock, when objects go, memory.
Public Gone As Long
Private Bad As Long, Good As Long
Private mV As Variant
Private mL() As Long

Private Type Plain
    X As Long
    Y As Double
End Type

Private Type Rec
    N As Byte
    S As String
    V As Variant
    A() As Long
    F(1 To 3) As Long
    T(1 To 2) As String
End Type

Private Sub Check(ByVal Name As String, ByVal Ok As Boolean)
    If Ok Then
        Good = Good + 1
    Else
        Bad = Bad + 1
        Console.WriteLine "FAILED: " & Name & " (Err " & Err.Number & ")"
    End If
End Sub

Private Function NewHolder() As Holder
    Set NewHolder = New Holder
End Function

Private Function MakeRec(ByVal S As String) As Rec
    MakeRec.S = S
    MakeRec.V = Array(1, S)
    ReDim MakeRec.A(2)
    MakeRec.A(1) = 11
    MakeRec.F(2) = 5
End Function

Private Function VarRec(ByVal S As String) As Variant
    VarRec = MakeRec(S)
End Function

Private Function TextOf(R As Rec) As String
    TextOf = R.S & R.V(1) & R.A(1) & R.F(2)
End Function

Private Sub Types()
    Dim p As Plain, q As Plain, r As Rec, r2 As Rec, v As Variant, w As Variant, ps(1) As Plain, rs() As Rec, x As Variant, s As String
    p.X = 4: p.Y = 1.5
    v = p: p.X = 5
    q = v: Check "plain Type", q.X = 4 And q.Y = 1.5
    Check "TypeName", TypeName(v) = "Plain" And VarType(v) = vbUserDefinedType And TypeName(p) = "Plain"
    Check "tests", Not IsArray(v) And Not IsObject(v) And Not IsEmpty(v) And Not IsNumeric(v)
    r = MakeRec("one"): v = r: r.S = "two": r.A(1) = 0
    r2 = v: Check "Type copied", TextOf(r2) = "oneone115"
    w = v: v = Empty: r2 = MakeRec("x"): r2 = w: Check "Variant copied", TextOf(r2) = "oneone115"
    r2 = VarRec("fn"): Check "from a function", TextOf(r2) = "fnfn115"
    Check "to a parameter", TextOf(VarRec("arg")) = "argarg115"
    v = Array(p, MakeRec("in")): r2 = v(1): q = v(0): Check "in Array", r2.S = "in" And q.X = 5
    v(0) = MakeRec("again"): r2 = v(0): Check "element stored", r2.S = "again"
    ps(0).X = 1: ps(1).X = 2: v = ps
    Check "array of Types", TypeName(v) = "Plain()" And VarType(v) = vbArray + vbUserDefinedType And UBound(v) = 1
    For Each x In v: q = x: s = s & q.X: Next
    Check "each Type in a Variant", s = "12"
    s = "": For Each q In ps: s = s & q.X: Next
    Check "each Type, typed", s = "12" And q.X = 0
    q.X = 9: v(1) = q: ps(1).X = 0: q = v(1): Check "Type into the array", q.X = 9
    ReDim rs(1): rs(0) = MakeRec("a"): rs(1) = MakeRec("b")
    v = rs: v(0) = MakeRec("c"): r2 = v(0): Check "Rec into the array", TextOf(r2) = "cc115"
    s = "": For Each r In v2(rs): s = s & TextOf(r): Next
    Check "each Rec of a function", s = "aa115bb115" And r.S = ""
    ReDim v(1 To 2) As Rec: v(2) = MakeRec("d"): ReDim Preserve v(1 To 3) As Rec: r2 = v(2)
    Check "ReDim As Rec", TextOf(r2) = "dd115" And TypeName(v) = "Rec()"
    On Error Resume Next
    q = v: Check "wrong Type: 13", Err.Number = 13: Err.Clear
    v = 5: q = v: Check "no Type: 13", Err.Number = 13 And q.X = 9: Err.Clear
    v = p: s = v: Check "Type as text: 13", Err.Number = 13: Err.Clear
    s = v & "x": Check "Type & text: 13", Err.Number = 13: Err.Clear
    v(1) = 1: Check "Type indexed: 13", Err.Number = 13: Err.Clear
End Sub

Private Function v2(R() As Rec) As Rec()
    v2 = R
End Function

Private Sub Typed()
    Dim l(1 To 3) As Long, x As Long, s As String, t As String, b(1) As Byte, y As Byte, h(1) As Holder, o As Holder, fs(1) As String * 3
    Dim v As Variant, c(1) As Currency, d As Currency, va(1) As Variant, r As Rec, n As Long
    l(1) = 1: l(2) = 2: l(3) = 3
    For Each x In l: s = s & x: x = 100: Next
    Check "typed Long", s = "123" And x = 0
    s = "": For Each x In l: If x = 2 Then Exit For
    Next
    Check "typed Exit For", x = 2
    s = "": For Each t In Split("a b c"): s = s & t & ".": Next
    Check "typed String", s = "a.b.c." And t = ""
    b(1) = 7: For Each y In b: n = n + y: Next: Check "typed Byte", n = 7
    c(0) = 1.25: s = "": For Each d In c: s = s & d: Next: Check "typed Currency", s = "1.250"
    Set h(0) = New Holder: Gone = 0
    s = "": For Each o In h: s = s & (o Is Nothing): Next
    Check "typed object", s = "FalseTrue" And Gone = 0 And (o Is Nothing)
    Set h(0) = Nothing: Check "object gone", Gone = 1
    fs(0) = "ab": fs(1) = "xyz"
    s = "": For Each t In fs: s = s & "[" & t & "]": Next: Check "String * n", s = "[ab ][xyz]"
    s = "": For Each v In fs: s = s & "[" & v & "]": Next: Check "String * n in a Variant", s = "[ab ][xyz]" And IsEmpty(v)
    va(0) = 1: va(1) = "q": s = "": For Each v In va: s = s & v: Next: Check "Variant array", s = "1q"
    r = MakeRec("m"): r.F(1) = 1: r.F(3) = 3: r.T(2) = "tt"
    s = "": For Each x In r.F: s = s & x: Next: Check "fixed member", s = "153"
    s = "": For Each t In r.T: s = s & "<" & t: Next: Check "fixed String member", s = "<<tt"
    s = "": For Each x In r.A: s = s & x: Next: Check "dynamic member", s = "0110"
    s = "": For Each v In r.V: s = s & v: Next: Check "Variant member", s = "1m"
    s = "": For Each x In l(): s = s & x: Next: Check "l()", s = "123"
End Sub

Private Sub ViaExitSub(ByVal How As Long)
    Dim x As Long, l(2) As Long, k As Long, v As Variant
    For Each x In mL
        For Each v In l
            Select Case How
            Case 1: Exit Sub
            Case 2: GoTo Out
            Case 3: On How - 2 GoTo Out, Never
            Case 4: Err.Raise 1000
            End Select
        Next
    Next
Never:
    Check "not here", False
Out:
End Sub

Private Sub Ways()
    Dim x As Variant, l() As Long, k As Long, n As Long, r() As Rec, s As String
    On Error Resume Next
    For k = 1 To 4
        ReDim mL(2)
        ViaExitSub k
        Check "way " & k, Err.Number = IIfL(k = 4, 1000, 0): Err.Clear
        ReDim mL(k): Check "unlocked " & k, Err.Number = 0: Err.Clear
    Next
    Do
        For Each x In mL
            Exit Do
        Next
    Loop
    Erase mL: Check "Exit Do", Err.Number = 0: Err.Clear
    ReDim l(2)
Again:
    For Each x In l
        n = n + 1
        If n < 5 Then GoTo Again
        Exit For
    Next
    ReDim l(1): Check "GoTo back to the loop", Err.Number = 0 And n = 5: Err.Clear
    ReDim r(2): ReDim r(1).A(1): r(1).V = Array(1, 2)
    For Each x In r(1).A
        ReDim r(3): n = Err.Number: Err.Clear
        ReDim r(1).A(3): Check "element's array locked", n = 10 And Err.Number = 10: Err.Clear
        r(1) = r(2): Check "Type locked", Err.Number = 10: Err.Clear
        r = v2(r): Check "array of it locked", Err.Number = 10: Err.Clear
        Exit For
    Next
    ReDim r(3): Check "unlocked after", Err.Number = 0: Err.Clear
    mV = Array(Array(1, 2), 3)
    For Each x In mV(0)
        mV = 1: n = Err.Number: Err.Clear
        mV(0) = 1: s = Err.Number: Err.Clear
        Check "nested locked", n = 10 And s = "10"
        mV(1) = 4: Check "its neighbour is free", Err.Number = 0: Err.Clear
    Next
    mV(0) = 1: Check "nested free", Err.Number = 0: Err.Clear
End Sub

Private Function IIfL(ByVal C As Boolean, ByVal A As Long, ByVal B As Long) As Long
    If C Then IIfL = A Else IIfL = B
End Function

Private Sub Handlers()
    Dim x As Variant, l() As Long, k As Long, n As Long
    On Error GoTo Bad
    ReDim l(3)
    For Each x In l
        k = k + 1
        If k = 2 Then n = 1 \ (k - 2)
        If k = 4 Then Err.Raise 1001
    Next
    Check "not here", False
Done:
    ReDim l(1): Check "Resume label unlocks", k = 4 And n = 7
    On Error GoTo 0
    Exit Sub
Bad:
    If Err.Number = 11 Then n = 7: Resume Next
    Resume Done
End Sub

Private Function First(ByVal V As Variant) As Variant
    Dim x As Variant
    For Each x In V
        First = x: Exit Function
    Next
End Function

Private Function Items() As Variant
    Items = Array(5, Array(6, 7))
End Function

Private Function Nums() As Long()
    Dim l() As Long
    ReDim l(1 To 2)
    l(1) = 8: l(2) = 9
    Nums = l
End Function

Private Sub Change(V As Variant)
    V = "changed"
End Sub

Private Sub AddOne(V As Variant)
    V = V + 1
End Sub

Private Sub Whole(L() As Long, ByVal N As Long)
    ReDim L(N)
End Sub

Private Function Log2(ByVal S As String, ByVal N As Long) As Long
    mV = mV & S
    Log2 = N
End Function

Private Sub Rest()
    Dim v As Variant, w As Variant, l() As Long, k As Long, s As String, h As Holder, o As Holder
    Check "result indexed", Items(0) = 5 And Items(1)(1) = 7 And Items()(0) = 5 And Nums(2) = 9 And Nums()(1) = 8
    Check "First", First(Array(3, 4)) = 3
    v = Array(1, 2): Change v(1): Check "ByRef element", v(1) = "changed"
    v = Nums: AddOne v(1): Check "ByRef element of a typed array", v(1) = 9
    Whole l(), 4: Check "l() as argument", UBound(l()) = 4
    l() = Nums(): Check "l() = ", UBound(l) = 2
    v = l(): Check "= l()", v(2) = 9
    Set h = New Holder: h.Any = Array(1, Array(2, 3)): Check "field indexed", h.Any(1)(1) = 3 And UBound(h.Any) = 1
    Gone = 0
    v = Array(New Holder, h, NewHolder()): Set o = v(0): Check "objects", v(1) Is h And Gone = 0
    v = 1: Check "two went", Gone = 1: Set o = Nothing: Check "the last went", Gone = 2
    v = Array(New Holder): w = v: v = 0: Gone = 0: Erase w: Check "Erase frees", Gone = 1
    ReDim v(2) As Holder: Set v(0) = New Holder: Gone = 0: ReDim Preserve v(3) As Holder: Check "Preserve keeps", Gone = 0
    ReDim v(1): Check "ReDim frees", Gone = 1 And TypeName(v) = "Object()"
    v = Array(Array(Array(1))): v(0)(0)(0) = 2: Check "three deep", v(0)(0)(0) = 2
    mV = "": w = Array(Array(1, 2), 3): k = w(Log2("a", 0))(Log2("b", 1)): Check "left to right", mV = "ab" And k = 2
    v = Array(1, 2, 3): v(0) = v(1) + v(2) * v(1): Check "sum", v(0) = 8
    For k = 0 To 2: v(k) = k * k: Next: Check "filled", v(2) = 4
    s = "": For Each v In Array(1, 2): For Each w In Array("a", "b"): s = s & v & w: Next w, v
    Check "Next w, v", s = "1a1b2a2b"
    ReDim l(0 To 0): v = l: v(0) = 2147483647: Check "largest", v(0) = 2147483647
    Check "missing", IsError(Array(1, , 3)(1))
    If v(0) > 5 Then s = "gt" Else s = "le"
    Check "If with an element", s = "gt"
    Select Case Items(0)
    Case 5: s = "five"
    End Select
    Check "Select Case", s = "five"
    Dim b() As Byte: b = "hi": Check "Byte array", UBound(b) = 3 And CStr(b) = "hi"
End Sub

Private Function Churn(ByVal N As Long) As Long
    Dim k As Long, v As Variant, x As Variant, r As Rec, w As Variant, t As String, b() As Byte
    On Error Resume Next
    For k = 1 To N
        v = Array(k, "text" & k, Array("in", MakeRec("r")), New Holder)
        w = v: v(1) = w: v(2)(0) = "longer text than before"
        For Each x In w
            t = TypeName(x)
            If k Mod 3 = 0 Then Exit For
        Next
        For Each r In v2B(k)
            t = r.S
            If k Mod 5 = 0 Then Err.Raise 1000
            If k Mod 7 = 0 Then GoTo Out
        Next
Out:
        ReDim Preserve v(5): Erase w
        v = MakeRec("z"): r = v: v(1) = 1
        b = t: v = b: t = v
        For Each t In Split("a b c d"): Next
        Change v
        v = 5: For Each x In v: Next
        Churn = Churn + 1
    Next
End Function

Private Function v2B(ByVal K As Long) As Rec()
    Dim r() As Rec
    ReDim r(1)
    r(0) = MakeRec("a" & K)
    v2B = r
End Function

Sub Main(): Console.Show
    Dim k As Long, n As Long
    Types
    Typed
    Ways
    Handlers
    Rest
    Gone = 0
    ' (a number on the command line: more rounds, to watch the memory)
    n = 30
    If Command$ <> "" Then n = CLng(Command$)
    For k = 1 To n
        Churn 1000
    Next
    Check "every object went", Gone = n * 1000
    Console.WriteLine Good & " passed, " & Bad & " failed"
End Sub
