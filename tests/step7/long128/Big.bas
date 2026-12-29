Attribute VB_Name = "Big"
Option Explicit
' Long128: arithmetic (cases.txt was worked out by another program), conversions, Variants, files, constants. Win64 and Linux.
Private Const TOP As Long128 = "170141183460469231731687303715884105727"
Private Const BOTTOM As Long128 = -TOP - 1
Private Const HALFWAY As Long128 = TOP \ 2 + 1
Private Const WIDE As Long128 = "&HFFFFFFFFFFFFFFFFFFFF"
Private Const MASKED As Long128 = WIDE And 65535
Private Type Mixed
    B As Byte
    V As Long128
    C As Integer
End Type
Private Mv As Long128
Private PerThread Own As Byte
Private PerThread Mine As Long128
Private Many(1 To 3) As Long128
Private Fails As Long, Count As Long

Private Sub Check(ByVal What As String, ByVal Ok As Boolean)
    Count = Count + 1
    If Ok Then Exit Sub
    Fails = Fails + 1
    Console.WriteLine "FAIL " & What
End Sub

Private Sub Same(ByVal What As String, ByVal Got As String, ByVal Want As String)
    Check What & ": " & Got & " (" & Want & " expected)", Got = Want
End Sub

Private Function Typed(ByVal Op As String, ByVal A As Long128, ByVal B As Long128) As String
    On Error GoTo Failed
    Select Case Op
    Case "+": Typed = A + B
    Case "-": Typed = A - B
    Case "*": Typed = A * B
    Case "\": Typed = A \ B
    Case "mod": Typed = A Mod B
    Case "and": Typed = A And B
    Case "or": Typed = A Or B
    Case "xor": Typed = A Xor B
    Case "hex": Typed = Hex(A)
    Case "cmp"
        If A < B Then Typed = "-1" Else If A = B Then Typed = "0" Else Typed = "1"
        If (A <= B) = (A > B) Or (A <> B) = (A = B) Or (A >= B) = (A < B) Then Typed = "wrong"
    End Select
    Exit Function
Failed:
    Typed = "E" & Err.Number
End Function

Private Function Loose(ByVal Op As String, ByVal A As Variant, ByVal B As Variant) As String
    Dim r As Variant
    On Error GoTo Failed
    Select Case Op
    Case "+": r = A + B
    Case "-": r = A - B
    Case "*": r = A * B
    Case "\": r = A \ B
    Case "mod": r = A Mod B
    Case "and": r = A And B
    Case "or": r = A Or B
    Case "xor": r = A Xor B
    Case "hex": Loose = Hex(A): Exit Function
    Case "cmp"
        If A < B Then Loose = "-1" Else If A = B Then Loose = "0" Else Loose = "1"
        Exit Function
    End Select
    If VarType(r) = vbDouble Then
        ' too large: the Double of the result
        Loose = "E6"
    ElseIf VarType(r) <> vbLong128 Then
        Loose = TypeName(r)
    Else
        Loose = r
    End If
    Exit Function
Failed:
    Loose = "E" & Err.Number
End Function

Private Sub Cases()
    Dim f As Long, op As String, a As String, b As String, r As String, x As Long128, y As Long128, n As Long, d As Double
    f = FreeFile
    Open "cases.txt" For Input As #f
    Do Until EOF(f)
        Input #f, op, a, b, r
        x = CLng128(a)
        y = CLng128(b)
        Same "text", CStr(x), a
        Same "typed " & a & " " & op & " " & b, Typed(op, x, y), r
        Same "Variant " & a & " " & op & " " & b, Loose(op, x, y), r
        ' the nearest Double and Single: as text gives them
        Check "Double of " & a, CDbl(x) = CDbl(a)
        Check "Single of " & a, CSng(x) = CSng(a)
        d = x
        If Abs(d) > 9.1E+15 And Abs(d) < 1.7E+38 Then Check "from Double " & a, CDbl(CLng128(d)) = d
        Same "hex and back", CStr(CLng128("&H" & Hex(x))), a
        Same "oct and back", CStr(CLng128("&O" & Oct(x))), a
        n = n + 1
    Loop
    Close #f
    Same "cases", CStr(n), "4000"
End Sub

Private Function ErrorOf(ByVal Text As String) As String
    Dim v As Long128
    On Error Resume Next
    v = Text
    If Err.Number <> 0 Then ErrorOf = "E" & Err.Number Else ErrorOf = v
End Function

Private Sub Texts()
    Same "top + 0.49", ErrorOf("170141183460469231731687303715884105727.49"), CStr(TOP)
    Same "top + 0.5", ErrorOf("170141183460469231731687303715884105727.5"), "E6"
    Same "bottom - 0.5", ErrorOf("-170141183460469231731687303715884105728.5"), CStr(BOTTOM)
    Same "bottom - 0.51", ErrorOf("-170141183460469231731687303715884105728.51"), "E6"
    Same "half even", ErrorOf("2.5") & ErrorOf("3.5") & ErrorOf("-0.5") & ErrorOf("0.50001"), "2401"
    Same "exponent", ErrorOf(" $1,234.5e30 "), "1234500000000000000000000000000000"
    Same "exponent", ErrorOf("1e39"), "E6"
    Same "exponent", ErrorOf("(1e38)"), "-100000000000000000000000000000000000000"
    Same "small", ErrorOf("9e-50"), "0"
    Same "no number", ErrorOf("12x") & ErrorOf("") & ErrorOf("&H") & ErrorOf("&HFG"), "E13E13E13E13"
    Same "pattern", ErrorOf("&HFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFF"), "-1"
    Same "pattern", ErrorOf("&HFFFFFFFFFFFFFFFF"), "18446744073709551615"
    Same "pattern", ErrorOf("&H1FFFFFFFFFFFFFFFFFFFFFFFFFFFFFFFF"), "E6"
    Same "Str", Str(TOP) & Str(BOTTOM), " " & CStr(TOP) & CStr(BOTTOM)
    Same "Format", Format(TOP, "0"), CStr(TOP)
    Same "Format", CStr(Len(Format(BOTTOM, "#,##0.00"))), "55"
    Same "names", TypeName(TOP) & VarType(TOP), "Long128128"
End Sub

Private Sub Constants()
    Same "TOP", CStr(TOP), "170141183460469231731687303715884105727"
    Same "BOTTOM", CStr(BOTTOM), "-170141183460469231731687303715884105728"
    Same "HALFWAY", CStr(HALFWAY), "85070591730234615865843651857942052864"
    Same "MASKED", CStr(MASKED), "65535"
    Same "Sgn", Sgn(TOP) & Sgn(BOTTOM) & Sgn(TOP - TOP), "1-10"
End Sub

Private Function KindOf(V As Variant) As String
    KindOf = TypeName(V) & " " & CStr(V)
End Function

Private Sub Mixtures()
    Dim v As Long128, c As Currency, d As Decimal, i As Integer, b As Byte, t As Boolean, x As Double, l As LongLong, da As Date, u As Variant
    v = 1000
    c = 2.5@
    i = 7
    b = 200
    t = True
    x = 0.5
    l = 9223372036854775807^
    d = "79228162514264337593543950335"
    da = #1/1/2000#
    Same "+ Integer", KindOf(v + i), "Long128 1007"
    Same "+ Byte", KindOf(b + v), "Long128 1200"
    Same "+ Boolean", KindOf(v + t), "Long128 999"
    Same "* LongLong", KindOf(l * v), "Long128 9223372036854775807000"
    Same "+ Currency", KindOf(v + c), "Currency 1002.5"
    Same "* Currency", KindOf(v * c), "Currency 2500"
    Same "+ Double", KindOf(v + x), "Double 1000.5"
    Same "+ Single", KindOf(v + CSng(x)), "Double 1000.5"
    Same "+ Decimal", KindOf(d - v), "Decimal 79228162514264337593543949335"
    Same "+ Date", KindOf(da + v), "Date " & CStr(da + 1000)
    Same "/", KindOf(v / i), "Double " & CStr(1000 / 7)
    Same "^", KindOf(v ^ 2), "Double 1000000"
    Same "\ Double", KindOf(v \ 2.5), "Long128 500"
    Same "\ text", KindOf(v \ "3"), "Long128 333"
    Same "+ text", KindOf(v + "3"), "Double 1003"
    Same "And text", KindOf(v And "36893488147419103240"), "Long128 8"
    Same "Eqv Imp", KindOf(v Eqv 3) & KindOf(v Imp 3) & KindOf(Not v), "Long128 " & (Not (1000 Xor 3)) & "Long128 " & ((Not 1000) Or 3) & "Long128 -1001"
    Same "minus", KindOf(-v), "Long128 -1000"
    u = v
    Same "V + Integer", KindOf(u + i), "Long128 1007"
    Same "V + Byte", KindOf(b + u), "Long128 1200"
    Same "V + Currency", KindOf(u + c), "Currency 1002.5"
    Same "V * Currency", KindOf(u * c), "Currency 2500"
    Same "V + Double", KindOf(u + x), "Double 1000.5"
    Same "V + Decimal", KindOf(d - u), "Decimal 79228162514264337593543949335"
    Same "V /", KindOf(u / 8), "Double 125"
    Same "V \ Double", KindOf(u \ 2.5), "Long128 500"
    Same "V \ text", KindOf(u \ "3"), "Long128 333"
    Same "V And Null", TypeName(u And Null) & KindOf(CLng128(0) And Null) & KindOf(u Or Null) & TypeName(u Xor Null), "NullLong128 0Long128 1000Null"
    Same "V Imp", KindOf(u Imp 3) & KindOf(Not u) & KindOf(-u), "Long128 " & ((Not 1000) Or 3) & "Long128 -1001Long128 -1000"
    u = BOTTOM
    Same "V -", TypeName(-u) & TypeName(Abs(u)) & KindOf(Abs(u + 1)), "DoubleDoubleLong128 " & TOP
    Same "V Int", KindOf(Int(u)) & KindOf(Fix(u)) & KindOf(Round(u, 2)) & Sgn(u), "Long128 " & u & "Long128 " & u & "Long128 " & u & "-1"
    Check "compare", TOP > d And d < TOP And TOP > c And BOTTOM < c And v > 999.5 And v = 1000@ And v <> 1000.0001@ And v < d
    Check "compare", TOP > 1.7E+38 And v = "1000" And v = 1000! And da > v And l < TOP
    u = TOP
    Check "V compare", u > d And d < u And u > c And u > 1.7E+38 And u <> 1000.0001@ And u > l And u = TOP And "a" > u
    u = v
    Check "V compare", u = 1000@ And u < 1000.0001@ And u = 1000! And u = 1000# And u = CDec(1000) And u > CDec("999.9")
    Check "conditions", CBool(v) And Not CBool(v - 1000) And IsNumeric(u)
End Sub

Private Function ConvertError(ByVal V As Long128, ByVal Kind As Long) As String
    Dim b As Byte, i As Integer, l As Long, q As LongLong, c As Currency, d As Decimal, u As Variant
    On Error GoTo Failed
    u = V
    Select Case Kind
    Case 1: b = V: ConvertError = b
    Case 2: i = V: ConvertError = i
    Case 3: l = V: ConvertError = l
    Case 4: q = V: ConvertError = q
    Case 5: c = V: ConvertError = c
    Case 6: d = V: ConvertError = d
    Case 11: b = u: ConvertError = b
    Case 12: i = u: ConvertError = i
    Case 13: l = u: ConvertError = l
    Case 14: q = u: ConvertError = q
    Case 15: c = u: ConvertError = c
    Case 16: d = u: ConvertError = d
    End Select
    Exit Function
Failed:
    ConvertError = "E" & Err.Number
End Function

Private Sub Conversions()
    Dim k As Long, m As Variant, n As Long, a As String, x As Decimal
    m = Array(0, "255", "32767", "2147483647", "9223372036854775807", "922337203685477", "79228162514264337593543950335")
    For k = 0 To 10 Step 10
        For n = 1 To 6
            Same "to type " & n + k, ConvertError(CLng128(m(n)), n + k), m(n)
            Same "to type " & n + k, ConvertError(CLng128(m(n)) + 1, n + k), "E6"
        Next
    Next
    Same "2^100", CStr(CLng128(1.2676506002282294E+30)), "1267650600228229401496703205376"
    Same "-2^127", CStr(CLng128(-1.7014118346046923E+38)), CStr(BOTTOM)
    Same "half", CLng128(2.5) & CLng128(3.5) & CLng128(-1.5) & CLng128(2.5@) & CLng128(CDec("3.5")) & CLng128(CDec("-79228162514264337593543950.335")), "24-224-79228162514264337593543950"
    On Error Resume Next
    k = 0
    m = CLng128(1.7014118346046923E+38): k = k + Err.Number: Err.Clear
    m = CLng128(1E+300): k = k + Err.Number: Err.Clear
    m = Abs(BOTTOM): k = k + Err.Number: Err.Clear
    m = -BOTTOM: k = k + Err.Number: Err.Clear
    m = CLng128(Null): k = k + Err.Number: Err.Clear
    m = BOTTOM \ -1: k = k + Err.Number: Err.Clear
    Same "errors", CStr(k), CStr(5 * 6 + 94)
    Same "bottom Mod -1", CStr(BOTTOM Mod -1), "0"
End Sub

Private Sub Loops()
    Dim v As Long128, s As String, u As Variant, n As Long
    For v = TOP - 2 To TOP
        n = n + 1
    Next
    Same "For to the top", n & " " & v, "3 " & TOP
    For v = 10 To 1 Step -3
        s = s & v & " "
    Next
    Same "For down", s & v, "10 7 4 1 -2"
    s = ""
    For u = CLng128(1) To 3
        s = s & TypeName(u) & u & " "
    Next
    Same "For Variant", s, "Long1281 Long1282 Long1283 "
    n = 0
    For u = TOP - 2 To TOP
        n = n + 1
        If n > 5 Then Exit For
    Next
    Same "For Variant to the top", CStr(n), "3"
    Select Case TOP
    Case 1 To 5: s = "a"
    Case Is < 1E+38: s = "b"
    Case TOP: s = "c"
    End Select
    Same "Select Case", s, "c"
    u = TOP
    Select Case u
    Case 1 To 5: s = "a"
    Case HALFWAY To TOP: s = "d"
    End Select
    Same "Select Case Variant", s, "d"
End Sub

Private Sub ByReference(ByRef V As Long128, Optional ByVal W As Long128 = 5, Optional ByRef Z As Long128)
    V = V * W + Z
End Sub

Private Function Taking(ParamArray P() As Variant) As String
    P(0) = P(0) + 1
    Taking = TypeName(P(0))
End Function

Private Function Work(ByVal A As Long128, B As Long128) As Long128
    Work = A * B
End Function

Private Sub Storage()
    Dim m As Mixed, n As Mixed, a() As Long128, v As Variant, x As Long128, t As Thread, c As New Collection, w As Variant, o As New Holder, f As Long
    Static st As Long128
    st = TOP
    Same "sizes", Len(m) & " " & LenB(m) & " " & (VarPtr(m.V) - VarPtr(m)) & " " & Len(x), "19 48 16 16"
    Check "places", (VarPtr(x) Mod 16) = 0 And (VarPtr(Mv) Mod 16) = 0 And (VarPtr(Many(1)) Mod 16) = 0 And (VarPtr(m) Mod 16) = 0 And (VarPtr(st) Mod 16) = 0
    m.V = TOP
    m.C = 5
    n = m
    Same "Type", n.V & n.C, TOP & "5"
    v = n
    n.V = 0
    n = v
    Same "Type in a Variant", CStr(n.V), CStr(TOP)
    ReDim a(1 To 5)
    a(3) = BOTTOM
    ReDim Preserve a(1 To 9)
    v = a
    Same "array", TypeName(v) & VarType(v) & v(3) & v(4), "Long128()8320" & BOTTOM & "0"
    v(9) = "12345678901234567890123456789"
    a = v
    Same "array back", CStr(a(9)), "12345678901234567890123456789"
    Check "array place", (VarPtr(a(1)) Mod 16) = 0
    ReDim v(1 To 2) As Long128
    v(2) = TOP
    Same "ReDim As", TypeName(v) & v(2), "Long128()" & TOP
    x = 6
    ByReference x
    ByReference x, 2, 1
    Same "ByRef", CStr(x), "61"
    Same "ParamArray", Taking(x) & x, "Long12862"
    v = Array(1, TOP, "z")
    Same "Array", TypeName(v(1)) & v(1), "Long128" & TOP
    Mv = 3
    Set t = CallNew Work(TOP \ 3, Mv)
    t.Wait
    Same "thread", TypeName(t.Result) & t.Result, "Long128" & (TOP \ 3) * 3
    c.Add TOP, "k"
    c.Add BOTTOM
    Same "Collection", c("k") & c(2) & c(CLng128(1)), TOP & "" & BOTTOM & TOP
    o.Value = TOP
    Same "class", CStr(o.Value) & o, TOP & "" & TOP
    o.Value = 1
    Same "default", KindOf(o + 1), "Long128 2"
    o.After = -1
    o.After2 = -2
    o.Dec = CDec("79228162514264337593543950335")
    o.Value = TOP
    o.Big = BOTTOM
    Same "class fields", o.Value & o.After & o.Dec & o.After2 & o.Big, TOP & "-179228162514264337593543950335-2" & BOTTOM
    Check "place in a class", o.Place = 0
    Own = 5
    Mine = TOP
    Check "place in a thread", (VarPtr(Mine) Mod 16) = 0 And Mine = TOP
    w = o
    Same "default in a Variant", TypeName(w), "Long128"
    ' files
    f = FreeFile
    Open "big.tmp" For Binary As #f
    v = TOP
    Put #f, 1, x
    Put #f, , v
    Put #f, , a
    x = 0
    v = Empty
    ReDim a(1 To 9)
    Get #f, 1, x
    Same "Get", x & " " & Loc(f), "62 16"
    Get #f, , v
    Get #f, , a
    Same "Get Variant", TypeName(v) & v & a(9), "Long128" & TOP & "12345678901234567890123456789"
    Same "size", CStr(LOF(f)), CStr(16 + 18 + 9 * 16)
    Close #f
    Open "big.tmp" For Output As #f
    Write #f, TOP, BOTTOM, 5
    Print #f, TOP; BOTTOM
    Close #f
    Open "big.tmp" For Input As #f
    Input #f, x, a(1), a(2)
    Same "Input #", x & a(1) & a(2), TOP & "" & BOTTOM & "5"
    Dim s As String
    Line Input #f, s
    Same "Print #", s, " " & TOP & " " & BOTTOM & " "
    Close #f
    Kill "big.tmp"
End Sub

Sub Main()
    Console.Show
    Cases
    Texts
    Constants
    Mixtures
    Conversions
    Loops
    Storage
    Console.WriteLine Count & " checks, failed: " & Fails
End Sub
