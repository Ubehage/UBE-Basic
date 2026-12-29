Attribute VB_Name = "VarCalc"
Option Explicit
' Operators on Variants in UBE beyond what VB6 can be compared with: LongLong, Err, objects, memory.
Private Bad As Long, Good As Long
Public Gone As Long

Private Sub Check(ByVal Name As String, ByVal Ok As Boolean)
    If Ok Then
        Good = Good + 1
    Else
        Bad = Bad + 1
        Console.WriteLine "FAILED: " & Name
    End If
End Sub

Private Function Is1(ByVal V As Variant, ByVal TypeText As String, ByVal Text As String) As Boolean
    Is1 = (TypeName(V) = TypeText And CStr(V) = Text)
    If Not Is1 Then Console.WriteLine "  " & TypeName(V) & " " & CStr(V)
End Function

Private Function Num(ByVal V As Variant) As Variant
    Num = V
End Function

Private Sub Round1(ByVal K As Long)
    Dim v As Variant, w As Variant, h As Holder, i As Long, s As String, x As Variant
    On Error Resume Next
    v = "text " & K: w = v & v & 5 & Null
    v = v + w: s = v & "x": s = s & w
    Set h = New Holder: Set x = h
    v = w - 5: v = h + 1: v = x & "a": v = CVErr(3) + w
    If w = "abc" Or w > v Then i = 1
    If w = 5 Then i = 2
    v = w Like "*5": v = -w: v = Not w
    v = "5": v = v * "3" - "1"
    Select Case w & "z"
    Case "a", 5: i = 3
    Case "b" To "c": i = 4
    Case Else: i = 5
    End Select
    For v = "1" To "2": s = v & s: Next
    For v = "a" To "2": Next
    v = "1": For v = v To 3: v = v & "": Next
End Sub

Sub Main(): Console.Show
    Dim v As Variant, w As Variant, ll As LongLong, i As Long, n As Long, big As Variant, small As Variant, f As Single, b As Boolean
    big = 9223372036854775807^: small = -big - 1
    Check "smallest", Is1(small, "LongLong", "-9223372036854775808")
    Check "add", Is1(big + 1, "Double", "9.22337203685478E+18") And Is1(big + 0, "LongLong", "9223372036854775807")
    Check "add below", Is1(small + -1, "Double", "-9.22337203685478E+18") And Is1(small + big, "LongLong", "-1")
    Check "sub", Is1(small - 1, "Double", "-9.22337203685478E+18") And Is1(big - -1, "Double", "9.22337203685478E+18") And Is1(-1 - small, "LongLong", "9223372036854775807")
    v = 0: Check "0 - small", Is1(v - small, "Double", "9.22337203685478E+18") And Is1(-small, "Double", "9.22337203685478E+18")
    v = 3037000500^: Check "mul", Is1(v * v, "Double", "9.22337203700025E+18") And Is1((v - 1) * (v - 1), "LongLong", "9223372030926249001")
    v = 4611686018427387904^: Check "mul edge", Is1(v * -2, "LongLong", "-9223372036854775808") And Is1(v * 2, "Double", "9.22337203685478E+18") And Is1(-2 * v, "LongLong", "-9223372036854775808")
    Check "mul -1", Is1(big * -1, "LongLong", "-9223372036854775807") And Is1(small * -1, "Double", "9.22337203685478E+18") And Is1(-1 * small, "Double", "9.22337203685478E+18")
    Check "mul 0", Is1(small * 0, "LongLong", "0")
    v = 100000: Check "Long", Is1(v * v, "LongLong", "10000000000") And Is1(v * 7, "Long", "700000")
    v = 5000000000^: Check "\", Is1(v \ 3, "LongLong", "1666666666") And Is1(v Mod 7, "LongLong", "2") And Is1(5000000000# \ Num(2), "LongLong", "2500000000")
    Check "logic", Is1(v And 4294967295^, "LongLong", "705032704") And Is1(Not v, "LongLong", "-5000000001")
    Check "with Double", Is1(v + 0.5, "Double", "5000000000.5") And Is1(v + 1!, "Double", "5000000001") And Is1(v + 1@, "Currency", "5000000001")
    On Error Resume Next
    v = small \ -1: Check "smallest \ -1", Err.Number = 6: Err.Clear
    v = 1: v = v / 0: Check "1 / 0", Err.Number = 11: Err.Clear
    v = 0: v = v / 0: Check "0 / 0", Err.Number = 6: Err.Clear
    v = 1 \ Num(0): Check "1 \ 0", Err.Number = 11: Err.Clear
    v = 1E+300: v = v * v: Check "Double overflow", Err.Number = 6 And v = 1E+300
    ' the program's Err stays when text is read in a comparison
    v = "abc": b = (v = 5): Check "Err kept", Err.Number = 6 And Not b
    Err.Clear
    Check "exact", big > 9223372036854775806^ And big = 9223372036854775807^
    v = "9223372036854775807": Check "text", v = 9223372036854775807^
    v = 0.1!: Check "Single and text", v = 0.1 And 0.1! = Num("0.1")
    v = Null: Check "Null", IsNull(v + 1) And IsNull(v = 1) And IsNull(v And True) And (v & "a") = "a"
    b = True: b = (v = 1): Check "Null into Boolean", Err.Number = 94 And b
    Err.Clear
    n = 0
    If v = 1 And True Then n = 1
    If Not (v = 1) Then n = n + 10
    If v = 1 Or n = 0 Then n = n + 100
    If (v = 1 Or v <> 1) Or False Then n = n + 1000
    Do While v = 1: n = -1: Exit Do: Loop
    Do Until v = 1: n = n + 10000: v = 1: Loop
    Check "conditions", n = 10100
    ' loops
    n = 0: For v = 9223372036854775806^ To big: n = n + 1: Next
    Check "LongLong loop", n = 2 And Is1(v, "Double", "9.22337203685478E+18")
    n = 0: For v = 2147483646 To 2147483647: n = n + 1: Next
    Check "Long loop", n = 2 And Is1(v, "LongLong", "2147483648")
    n = 0: For v = 922337203685476@ To 922337203685477@: n = n + 1: Next
    Check "Currency loop", n = 2 And Err.Number = 0 And Is1(v, "Currency", "922337203685477")
    n = 0: For v = 1 To 3: If v = 2 Then Exit For
    n = n + 1: Next
    Check "Exit For", n = 1 And v = 2
    n = 0
    For v = 1 To 2: For w = v To 3 Step 2: n = n * 10 + w: Next w, v
    Check "nested", n = 132
    ' objects are let go
    Gone = 0
    Err.Clear
    Set v = New Holder: v = Empty: Check "let go", Gone = 1
    For i = 1 To 30000: Round1 i: Next
    Console.WriteLine Good & " passed, " & Bad & " failed"
End Sub
