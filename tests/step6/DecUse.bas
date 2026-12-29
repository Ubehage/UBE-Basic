Attribute VB_Name = "DecUse"
Option Explicit
' Decimal as a type of its own (UBE only): variables, arrays, members, Types, parameters, results, constants, loops,
' threads. Every line says ok; a wrong one shows the values.
Private Type Sale
    Name As String
    Price As Decimal
    Parts(1 To 2) As Decimal
    Count As Integer
End Type
Private Const SHARE As Decimal = 0.25
Private Const BIG As Decimal = "79228162514264337593543950335"
Private Const THIRD As Decimal = SHARE / 0.75
Private Const PRECISE As Decimal = "1.0000000000000000000000000001"
Private Const SUM3 As Decimal = PRECISE + 1.5@ * 2
Private Const TEXTED As String = SHARE & "/" & PRECISE
Private Const WHOLE As Long = PRECISE * 7
Private mTotal As Decimal
Private mCount As Long, mBad As Long

Private Sub Check(ByVal What As String, ByVal Got As String, ByVal Want As String)
    mCount = mCount + 1
    If Got <> Want Then mBad = mBad + 1: Console.WriteLine What & ": " & Got & " instead of " & Want
End Sub

Private Function Twice(ByVal X As Decimal) As Decimal
    Twice = X + X
End Function

Private Sub Bump(X As Decimal, Optional ByVal By As Decimal = 0.5, Optional Also As Decimal)
    X = X + By + Also
    Also = 9
End Sub

Private Function Many() As Decimal()
    Dim a(0 To 2) As Decimal
    a(1) = "2.50"
    a(2) = -1
    Many = a
End Function

Private Function AddUp(ByVal A As Integer, ByVal X As Decimal, ByVal S As String, ByVal Y As Decimal) As Decimal
    AddUp = X + Y + A + CDec(S)
End Function

Private Sub Worker(ByVal A As Integer, ByVal X As Decimal, ByVal S As String, ByVal Y As Decimal)
    mTotal = AddUp(A, X, S, Y)
End Sub

Private Function Fails(ByVal N As Long) As Long
    Dim d As Decimal, l As Long, c As Currency
    On Error Resume Next
    Select Case N
    Case 1: d = BIG + 1
    Case 2: d = BIG: d = d * 2
    Case 3: d = 0: d = 1 / d
    Case 4: d = 0: d = d / d
    Case 5: d = "abc"
    Case 6: d = 5000000000#: l = d
    Case 7: d = BIG: c = d
    Case 8: d = 1E+29
    Case 9: d = 1.5: d = Round(d, -1)
    Case 10: d = Null
    Case 11: d = 5: d = d \ CDec(0.4)
    End Select
    Fails = Err.Number
End Function

Sub Main(): Console.Show
    Dim d As Decimal, e As Decimal, i As Long, s As String, v As Variant, u As Sale, w As Sale, a() As Decimal, x As Double, t As Thread, h As New DecHolder, o As Variant
    Check "empty", d, "0"
    d = "0.1"
    For i = 1 To 9: d = d + "0.1": Next
    Check "ten tenths", d, "1"
    Check "exact", d = 1, "True"
    Check "size", LenB(d) & " " & TypeName(d) & " " & VarType(d), "16 Decimal 14"
    Check "constants", SHARE & " " & BIG & " " & THIRD & " " & SUM3, "0.25 79228162514264337593543950335 0.3333333333333333333333333333 4.0000000000000000000000000001"
    Check "constant text", TEXTED & " " & WHOLE, "0.25/1.0000000000000000000000000001 7"
    Check "run time", SHARE / CDec(0.75) = THIRD, "True"
    Check "function", Twice(1.05) & Twice("3"), "2.16"
    d = 1: Bump d
    Check "optional", d, "1.5"
    e = 2: Bump d, 1, e
    Check "by reference", d & " " & e, "4.5 9"
    a = Many()
    Check "array", a(1) & a(2) & UBound(a), "2.5-12"
    Bump a(2), , a(0)
    Check "elements", a(2) & " " & a(0), "-0.5 9"
    u.Name = "x": u.Price = 9.95: u.Parts(2) = u.Price * 3: u.Count = 4
    w = u
    Check "type", w.Name & w.Price & " " & w.Parts(2) & " " & w.Count & " " & LenB(w), "x9.95 29.85 4 64"
    v = w.Price
    Check "variant", TypeName(v) & v, "Decimal9.95"
    d = v
    Check "from variant", d, "9.95"
    Check "mixed types", TypeName(d + 1) & TypeName(1.5@ * d) & TypeName(d / 2.5) & TypeName("3" * d) & TypeName(d ^ 2) & TypeName(d \ 2) & TypeName(-d), "DecimalDecimalDecimalDecimalDoubleLongLongDecimal"
    Check "minus zero", -(d - d) & Sgn(-(d - d)) & ((-(d - d)) = 0), "00True"
    Check "logic", (d And 7) & (d Mod 4) & (Not d) & (d \ 3), "22-113"
    Check "singles", (CDec("0.1") = 0.1!) & (CDec("0.1") = 0.1) & (CDec(16777217) = 16777217#), "TrueTrueTrue"
    Check "text", (CDec("1.50") = "1.5") & (CDec(5) < "10") & ("2" > CDec(1.5)), "TrueTrueTrue"
    Check "functions", Abs(CDec(-1.5)) & Int(CDec(-1.5)) & Fix(CDec(-1.5)) & Sgn(CDec(-1.5)) & Str$(CDec(-0.5)) & Str$(CDec(0.5)), "1.5-2-1-1-.5 .5"
    Check "round", Round(CDec("2.5")) & Round(CDec("3.5")) & Round(CDec("1.125"), 2) & Round(CDec("-1.125"), 2) & Round(CDec("1.5"), 40), "241.13-1.131.5"
    Check "hex", Hex(CDec(255.4)), "FF"
    s = ""
    For d = 0 To 1 Step 0.25: s = s & d & ";": Next
    Check "for", s & d, "0;0.25;0.5;0.75;1;1.25"
    s = ""
    For d = 2 To "0.5" Step -0.5: s = s & d & ";": Next
    Check "for down", s & d, "2;1.5;1;0.5;0"
    s = ""
    For d = CDec(BIG) - 1 To BIG: s = s & "x": Next
    Check "for at the end", s & Err.Number & (d = BIG), "xx0True"
    s = ""
    For i = 1 To 4
        d = i * CDec("0.5")
        Select Case d
        Case 0.5: s = s & "half "
        Case 1 To CDec("1.5"): s = s & "mid "
        Case Is >= "2": s = s & "end"
        End Select
    Next
    Check "select", s, "half mid mid end"
    d = 0
    If d Then s = "yes" Else s = "no"
    d = "0.0000000000000000000000000001"
    If d Then s = s & "yes"
    Check "condition", s & CBool(d), "noyesTrue"
    x = CDec("1.000000000000000111")
    Check "nearest Double", x = 1, "True"
    h.Amount = 12.5
    h.Amount = h.Amount * 2
    Check "class", h.Amount & " " & h.Half & " " & (h + 1), "25 12.5 13.5"
    Set o = h
    Check "default value", TypeName(o + 1) & (o + 1), "Decimal13.5"
    h.Kept = 7.25
    Check "property", h.Kept, "7.25"
    Set t = CallNew Worker(1, 2.5, "3.25", "0.0000000001")
    t.Wait
    Check "thread", mTotal, "6.7500000001"
    s = ""
    For i = 1 To 11: s = s & Fails(i) & " ": Next
    Check "errors", s, "6 6 11 11 13 6 6 6 5 94 11 "
    Console.WriteLine mCount - mBad & " of " & mCount & " ok"
End Sub
