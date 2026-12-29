Attribute VB_Name = "DateOps"
Option Explicit
' Dates: every operator with a typed Date beside every type, Dates in Variants beside every type, conversions, the number
' functions, For and Select Case. VB6 and UBE compile this same file, and their outputs are compared
' (vb6-lang/measure/m114-dates holds VB6's). A Date is written as its Double: its text differs on purpose (DateUse).
' The typed part was written by a script.
Private Const LAST As Long = 24
Private Const C1 As Date = #2/29/2000#
Private Const C2 = #1/2/2003 1:30:00 PM#
Private Const C3 As Date = 5
Private Const C4 = C1 + 1
Private Const C5 As Double = C1
Private mV(1 To LAST) As Variant
Private mLine As String

Private Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

Private Sub Head(ByVal Name As String, ByVal I As Long, ByVal K As Long)
    mLine = Name & Str$(I) & Str$(K) & ":"
    Err.Clear
End Sub

Private Sub Done1()
    W mLine
End Sub

' The text of a number with "." on every PC.
Private Function Dots(ByVal Text As String) As String
    Dim i As Long
    For i = 1 To Len(Text)
        If Mid$(Text, i, 1) = "," Then Mid$(Text, i, 1) = "."
    Next
    Dots = Text
End Function

Private Function Show(ByVal V As Variant) As String
    Dim s As String
    If VarType(V) = 1 Then Show = "Null": Exit Function
    If VarType(V) = 11 Then
        If V Then Show = "T" Else Show = "F"
        Exit Function
    End If
    If VarType(V) = 7 Then s = CDbl(V) Else s = V
    Show = Mid$("EmNuI L F D C DaS ObErB VaUnDe    Y       L ", VarType(V) * 2 + 1, 2)
    Show = Trim$(Show) & Dots(s)
End Function

Private Sub Add(ByVal V As Variant)
    If Err.Number <> 0 Then
        mLine = mLine & " e" & Err.Number
        Err.Clear
    Else
        mLine = mLine & " " & Show(V)
    End If
End Sub

Private Function TheDate(ByVal N As Long) As Date
    Select Case N
    Case 1: TheDate = #1/15/2000 1:30:00 PM#
    Case 2: TheDate = #6:00:00 AM#
    Case 3: TheDate = CDate(-1.25)
    Case 4: TheDate = #12/31/9999#
    Case 5: TheDate = 0
    End Select
End Function

' A Date beside a Byte, both typed.
Private Sub WithByte()
    Dim d As Date, x As Byte, i As Long, k As Long, r As Variant
    On Error Resume Next
    For i = 1 To 5
        d = TheDate(i)
        For k = 1 To 3
            Select Case k
            Case 1: x = 2
            Case 2: x = 0
            Case 3: x = 200
            End Select
            Head "Byte", i, k
            r = d + x: Add r
            r = x + d: Add r
            r = d - x: Add r
            r = x - d: Add r
            r = d * x: Add r
            r = x * d: Add r
            r = d / x: Add r
            r = x / d: Add r
            r = d \ x: Add r
            r = x \ d: Add r
            r = d Mod x: Add r
            r = x Mod d: Add r
            r = d ^ x: Add r
            r = x ^ d: Add r
            r = d And x: Add r
            r = x And d: Add r
            r = d Or x: Add r
            r = x Or d: Add r
            r = d Xor x: Add r
            r = x Xor d: Add r
            r = d Eqv x: Add r
            r = x Eqv d: Add r
            r = d Imp x: Add r
            r = x Imp d: Add r
            r = d = x: Add r
            r = x = d: Add r
            r = d <> x: Add r
            r = x <> d: Add r
            r = d < x: Add r
            r = x < d: Add r
            r = d > x: Add r
            r = x > d: Add r
            r = d <= x: Add r
            r = x <= d: Add r
            r = d >= x: Add r
            r = x >= d: Add r
            r = x: d = x: Add d: d = TheDate(i)
            Done1
        Next
    Next
End Sub

' A Date beside a Boolean, both typed.
Private Sub WithBoolean()
    Dim d As Date, x As Boolean, i As Long, k As Long, r As Variant
    On Error Resume Next
    For i = 1 To 5
        d = TheDate(i)
        For k = 1 To 2
            Select Case k
            Case 1: x = True
            Case 2: x = False
            End Select
            Head "Boolean", i, k
            r = d + x: Add r
            r = x + d: Add r
            r = d - x: Add r
            r = x - d: Add r
            r = d * x: Add r
            r = x * d: Add r
            r = d / x: Add r
            r = x / d: Add r
            r = d \ x: Add r
            r = x \ d: Add r
            r = d Mod x: Add r
            r = x Mod d: Add r
            r = d ^ x: Add r
            r = x ^ d: Add r
            r = d And x: Add r
            r = x And d: Add r
            r = d Or x: Add r
            r = x Or d: Add r
            r = d Xor x: Add r
            r = x Xor d: Add r
            r = d Eqv x: Add r
            r = x Eqv d: Add r
            r = d Imp x: Add r
            r = x Imp d: Add r
            r = d = x: Add r
            r = x = d: Add r
            r = d <> x: Add r
            r = x <> d: Add r
            r = d < x: Add r
            r = x < d: Add r
            r = d > x: Add r
            r = x > d: Add r
            r = d <= x: Add r
            r = x <= d: Add r
            r = d >= x: Add r
            r = x >= d: Add r
            r = x: d = x: Add d: d = TheDate(i)
            Done1
        Next
    Next
End Sub

' A Date beside a Integer, both typed.
Private Sub WithInteger()
    Dim d As Date, x As Integer, i As Long, k As Long, r As Variant
    On Error Resume Next
    For i = 1 To 5
        d = TheDate(i)
        For k = 1 To 3
            Select Case k
            Case 1: x = 2
            Case 2: x = -7
            Case 3: x = 0
            End Select
            Head "Integer", i, k
            r = d + x: Add r
            r = x + d: Add r
            r = d - x: Add r
            r = x - d: Add r
            r = d * x: Add r
            r = x * d: Add r
            r = d / x: Add r
            r = x / d: Add r
            r = d \ x: Add r
            r = x \ d: Add r
            r = d Mod x: Add r
            r = x Mod d: Add r
            r = d ^ x: Add r
            r = x ^ d: Add r
            r = d And x: Add r
            r = x And d: Add r
            r = d Or x: Add r
            r = x Or d: Add r
            r = d Xor x: Add r
            r = x Xor d: Add r
            r = d Eqv x: Add r
            r = x Eqv d: Add r
            r = d Imp x: Add r
            r = x Imp d: Add r
            r = d = x: Add r
            r = x = d: Add r
            r = d <> x: Add r
            r = x <> d: Add r
            r = d < x: Add r
            r = x < d: Add r
            r = d > x: Add r
            r = x > d: Add r
            r = d <= x: Add r
            r = x <= d: Add r
            r = d >= x: Add r
            r = x >= d: Add r
            r = x: d = x: Add d: d = TheDate(i)
            Done1
        Next
    Next
End Sub

' A Date beside a Long, both typed.
Private Sub WithLong()
    Dim d As Date, x As Long, i As Long, k As Long, r As Variant
    On Error Resume Next
    For i = 1 To 5
        d = TheDate(i)
        For k = 1 To 3
            Select Case k
            Case 1: x = 3
            Case 2: x = 3000000
            Case 3: x = -100000
            End Select
            Head "Long", i, k
            r = d + x: Add r
            r = x + d: Add r
            r = d - x: Add r
            r = x - d: Add r
            r = d * x: Add r
            r = x * d: Add r
            r = d / x: Add r
            r = x / d: Add r
            r = d \ x: Add r
            r = x \ d: Add r
            r = d Mod x: Add r
            r = x Mod d: Add r
            r = d ^ x: Add r
            r = x ^ d: Add r
            r = d And x: Add r
            r = x And d: Add r
            r = d Or x: Add r
            r = x Or d: Add r
            r = d Xor x: Add r
            r = x Xor d: Add r
            r = d Eqv x: Add r
            r = x Eqv d: Add r
            r = d Imp x: Add r
            r = x Imp d: Add r
            r = d = x: Add r
            r = x = d: Add r
            r = d <> x: Add r
            r = x <> d: Add r
            r = d < x: Add r
            r = x < d: Add r
            r = d > x: Add r
            r = x > d: Add r
            r = d <= x: Add r
            r = x <= d: Add r
            r = d >= x: Add r
            r = x >= d: Add r
            r = x: d = x: Add d: d = TheDate(i)
            Done1
        Next
    Next
End Sub

' A Date beside a Single, both typed.
Private Sub WithSingle()
    Dim d As Date, x As Single, i As Long, k As Long, r As Variant
    On Error Resume Next
    For i = 1 To 5
        d = TheDate(i)
        For k = 1 To 2
            Select Case k
            Case 1: x = 0.5
            Case 2: x = 1E+20
            End Select
            Head "Single", i, k
            r = d + x: Add r
            r = x + d: Add r
            r = d - x: Add r
            r = x - d: Add r
            r = d * x: Add r
            r = x * d: Add r
            r = d / x: Add r
            r = x / d: Add r
            r = d \ x: Add r
            r = x \ d: Add r
            r = d Mod x: Add r
            r = x Mod d: Add r
            r = d ^ x: Add r
            r = x ^ d: Add r
            r = d And x: Add r
            r = x And d: Add r
            r = d Or x: Add r
            r = x Or d: Add r
            r = d Xor x: Add r
            r = x Xor d: Add r
            r = d Eqv x: Add r
            r = x Eqv d: Add r
            r = d Imp x: Add r
            r = x Imp d: Add r
            r = d = x: Add r
            r = x = d: Add r
            r = d <> x: Add r
            r = x <> d: Add r
            r = d < x: Add r
            r = x < d: Add r
            r = d > x: Add r
            r = x > d: Add r
            r = d <= x: Add r
            r = x <= d: Add r
            r = d >= x: Add r
            r = x >= d: Add r
            r = x: d = x: Add d: d = TheDate(i)
            Done1
        Next
    Next
End Sub

' A Date beside a Double, both typed.
Private Sub WithDouble()
    Dim d As Date, x As Double, i As Long, k As Long, r As Variant
    On Error Resume Next
    For i = 1 To 5
        d = TheDate(i)
        For k = 1 To 3
            Select Case k
            Case 1: x = 1.1
            Case 2: x = 10000000000#
            Case 3: x = -0.75
            End Select
            Head "Double", i, k
            r = d + x: Add r
            r = x + d: Add r
            r = d - x: Add r
            r = x - d: Add r
            r = d * x: Add r
            r = x * d: Add r
            r = d / x: Add r
            r = x / d: Add r
            r = d \ x: Add r
            r = x \ d: Add r
            r = d Mod x: Add r
            r = x Mod d: Add r
            r = d ^ x: Add r
            r = x ^ d: Add r
            r = d And x: Add r
            r = x And d: Add r
            r = d Or x: Add r
            r = x Or d: Add r
            r = d Xor x: Add r
            r = x Xor d: Add r
            r = d Eqv x: Add r
            r = x Eqv d: Add r
            r = d Imp x: Add r
            r = x Imp d: Add r
            r = d = x: Add r
            r = x = d: Add r
            r = d <> x: Add r
            r = x <> d: Add r
            r = d < x: Add r
            r = x < d: Add r
            r = d > x: Add r
            r = x > d: Add r
            r = d <= x: Add r
            r = x <= d: Add r
            r = d >= x: Add r
            r = x >= d: Add r
            r = x: d = x: Add d: d = TheDate(i)
            Done1
        Next
    Next
End Sub

' A Date beside a Currency, both typed.
Private Sub WithCurrency()
    Dim d As Date, x As Currency, i As Long, k As Long, r As Variant
    On Error Resume Next
    For i = 1 To 5
        d = TheDate(i)
        For k = 1 To 2
            Select Case k
            Case 1: x = 1.25@
            Case 2: x = -3@
            End Select
            Head "Currency", i, k
            r = d + x: Add r
            r = x + d: Add r
            r = d - x: Add r
            r = x - d: Add r
            r = d * x: Add r
            r = x * d: Add r
            r = d / x: Add r
            r = x / d: Add r
            r = d \ x: Add r
            r = x \ d: Add r
            r = d Mod x: Add r
            r = x Mod d: Add r
            r = d ^ x: Add r
            r = x ^ d: Add r
            r = d And x: Add r
            r = x And d: Add r
            r = d Or x: Add r
            r = x Or d: Add r
            r = d Xor x: Add r
            r = x Xor d: Add r
            r = d Eqv x: Add r
            r = x Eqv d: Add r
            r = d Imp x: Add r
            r = x Imp d: Add r
            r = d = x: Add r
            r = x = d: Add r
            r = d <> x: Add r
            r = x <> d: Add r
            r = d < x: Add r
            r = x < d: Add r
            r = d > x: Add r
            r = x > d: Add r
            r = d <= x: Add r
            r = x <= d: Add r
            r = d >= x: Add r
            r = x >= d: Add r
            r = x: d = x: Add d: d = TheDate(i)
            Done1
        Next
    Next
End Sub

' A Date beside a Date, both typed.
Private Sub WithDate()
    Dim d As Date, x As Date, i As Long, k As Long, r As Variant
    On Error Resume Next
    For i = 1 To 5
        d = TheDate(i)
        For k = 1 To 3
            Select Case k
            Case 1: x = #1/1/2000#
            Case 2: x = #6:00:00 AM#
            Case 3: x = #12/31/9999#
            End Select
            Head "Date", i, k
            r = d + x: Add r
            r = x + d: Add r
            r = d - x: Add r
            r = x - d: Add r
            r = d * x: Add r
            r = x * d: Add r
            r = d / x: Add r
            r = x / d: Add r
            r = d \ x: Add r
            r = x \ d: Add r
            r = d Mod x: Add r
            r = x Mod d: Add r
            r = d ^ x: Add r
            r = x ^ d: Add r
            r = d And x: Add r
            r = x And d: Add r
            r = d Or x: Add r
            r = x Or d: Add r
            r = d Xor x: Add r
            r = x Xor d: Add r
            r = d Eqv x: Add r
            r = x Eqv d: Add r
            r = d Imp x: Add r
            r = x Imp d: Add r
            r = d = x: Add r
            r = x = d: Add r
            r = d <> x: Add r
            r = x <> d: Add r
            r = d < x: Add r
            r = x < d: Add r
            r = d > x: Add r
            r = x > d: Add r
            r = d <= x: Add r
            r = x <= d: Add r
            r = d >= x: Add r
            r = x >= d: Add r
            r = x: d = x: Add d: d = TheDate(i)
            Done1
        Next
    Next
End Sub

' A Date beside a String, both typed.
Private Sub WithString()
    Dim d As Date, x As String, i As Long, k As Long, r As Variant
    On Error Resume Next
    For i = 1 To 5
        d = TheDate(i)
        For k = 1 To 5
            Select Case k
            Case 1: x = "3"
            Case 2: x = "2000-01-15"
            Case 3: x = "abc"
            Case 4: x = ""
            Case 5: x = "True"
            End Select
            Head "String", i, k
            r = d + x: Add r
            r = x + d: Add r
            r = d - x: Add r
            r = x - d: Add r
            r = d * x: Add r
            r = x * d: Add r
            r = d / x: Add r
            r = x / d: Add r
            r = d \ x: Add r
            r = x \ d: Add r
            r = d Mod x: Add r
            r = x Mod d: Add r
            r = d ^ x: Add r
            r = x ^ d: Add r
            r = d And x: Add r
            r = x And d: Add r
            r = d Or x: Add r
            r = x Or d: Add r
            r = d Xor x: Add r
            r = x Xor d: Add r
            r = d Eqv x: Add r
            r = x Eqv d: Add r
            r = d Imp x: Add r
            r = x Imp d: Add r
            r = d = x: Add r
            r = x = d: Add r
            r = d <> x: Add r
            r = x <> d: Add r
            r = d < x: Add r
            r = x < d: Add r
            r = d > x: Add r
            r = x > d: Add r
            r = d <= x: Add r
            r = x <= d: Add r
            r = d >= x: Add r
            r = x >= d: Add r
            r = x: d = x: Add d: d = TheDate(i)
            Done1
        Next
    Next
End Sub

' ---------------------------------------------------------------- in Variants

Private Function Calc(ByVal N As Long, A As Variant, B As Variant) As Variant
    Select Case N
    Case 1: Calc = A + B
    Case 2: Calc = A - B
    Case 3: Calc = A * B
    Case 4: Calc = A / B
    Case 5: Calc = A \ B
    Case 6: Calc = A Mod B
    Case 7: Calc = A ^ B
    Case 8: Calc = A And B
    Case 9: Calc = A Eqv B
    Case 10: Calc = (A = B)
    Case 11: Calc = (A < B)
    Case 12: Calc = (A >= B)
    End Select
End Function

Private Function OpName(ByVal N As Long) As String
    OpName = Trim$(Mid$("+   -   *   /   \   Mod ^   And Eqv =   <   >=  ", N * 4 - 3, 4))
End Function

Private Sub Fill()
    Dim i As Long
    For i = 1 To 5: mV(i) = TheDate(i): Next
    mV(6) = #1/1/2000#
    mV(7) = Empty
    mV(8) = Null
    mV(9) = True
    mV(10) = CByte(200)
    mV(11) = 7
    mV(12) = 100000
    mV(13) = 3000000
    mV(14) = 0.5!
    mV(15) = 1E+30
    mV(16) = 0.1
    mV(17) = 3.3333@
    mV(18) = CDec(2)
    mV(19) = "5"
    mV(20) = "2000-01-15"
    mV(21) = "abc"
    mV(22) = CVErr(5)
    mV(23) = -700000
    mV(24) = ""
End Sub

Private Sub Operators()
    Dim n As Long, i As Long, k As Long, r As Variant
    On Error Resume Next
    For n = 1 To 12
        For i = 1 To LAST
            mLine = OpName(n) & Str$(i) & ":"
            For k = 1 To LAST
                If i <= 6 Or k <= 6 Then r = Calc(n, mV(i), mV(k)): Add r
            Next
            W mLine
        Next
    Next
    mLine = "minus"
    For i = 1 To 6: r = -mV(i): Add r: Next
    W mLine: mLine = "not"
    For i = 1 To 6: r = Not mV(i): Add r: Next
    W mLine
End Sub

' A typed value beside a Date in a Variant, and the other way round.
Private Sub Mixed()
    Dim i As Long, d As Date, v As Variant, n As Long, x As Double, s As String, r As Variant
    On Error Resume Next
    For i = 1 To LAST
        Head "mixed", i, 0
        v = mV(i)
        d = TheDate(1): n = 36540: x = 36540.5625: s = "2000-01-15"
        r = d + v: Add r
        r = v - d: Add r
        r = (d = v): Add r
        r = (v < d): Add r
        r = n + v: Add r
        r = (v = n): Add r
        r = (v = x): Add r
        r = (v > x): Add r
        r = (v = s): Add r
        r = (s < v): Add r
        d = v: Add d
        r = CDate(v): Add r
        r = CVDate(v): Add r
        r = IsDate(v): Add r
        r = IsNumeric(v): Add r
        W mLine
    Next
End Sub

Private Sub Conversions()
    Dim i As Long, v As Variant, c As Currency, l As Long, n As Integer, y As Byte, f As Single, x As Double, b As Boolean, d As Date
    On Error Resume Next
    For i = 1 To 6
        mLine = "to" & Str$(i) & ":"
        d = mV(i)
        y = d: Add y
        n = d: Add n
        l = d: Add l
        f = d: Add f
        x = d: Add x
        c = d: Add c
        b = d: Add b
        y = mV(i): Add y
        n = mV(i): Add n
        l = mV(i): Add l
        f = mV(i): Add f
        x = mV(i): Add x
        c = mV(i): Add c
        b = mV(i): Add b
        v = CDec(d): Add v
        v = Abs(d): Add v
        v = Sgn(d): Add v
        v = Int(d): Add v
        v = Fix(d): Add v
        v = Round(d): Add v
        v = Round(d, 1): Add v
        v = Abs(mV(i)): Add v
        v = Sgn(mV(i)): Add v
        v = Int(mV(i)): Add v
        v = Fix(mV(i)): Add v
        v = Round(mV(i)): Add v
        v = Round(mV(i), 1): Add v
        v = Hex$(d): Add v
        v = Oct$(mV(i)): Add v
        v = Sqr(d): Add v
        v = -d: Add v
        v = Not d: Add v
        v = LenB(d): Add v
        v = Len(d): Add v
        v = CVar(d): Add v
        If d Then Add "true" Else Add "false"
        If mV(i) Then Add "true" Else Add "false"
        mLine = mLine & " " & TypeName(mV(i)) & VarType(mV(i)) & IsNumeric(mV(i)) & IsDate(mV(i)) & TypeName(d)
        W mLine
    Next
End Sub

Private Sub Ranges()
    Dim d As Date, x As Double, i As Long, v As Variant, n As Long
    On Error Resume Next
    mLine = "range"
    d = 2958465.99999999: Add d
    d = 2958466: Add d
    x = 2958465.9999999995: d = x: Add d
    x = 2958466: d = x: Add d
    v = x: d = v: Add d
    d = CDate(v): Add d
    d = CDate(x): Add d
    n = 2958466: d = n: Add d
    d = CDate(n): Add d
    v = n: d = v: Add d
    v = CDate(1): v = v + 5000000: Add v
    v = CDate(1): v = v * 2: Add v
    d = #12/31/9999#: d = d + 1: Add d
    v = d + 5000000: Add v
    d = 1: d = d * 3: Add d
    d = True: Add d
    d = 1.5@: Add d
    d = "36540": Add d
    d = CDate("36540"): Add d
    v = "36540": d = v: Add d
    d = CDate(v): Add d
    d = "2000-01-15 13:30": Add d
    d = "13:30:15": Add d
    d = Null: Add d
    v = CVDate(Null): Add v
    d = CDate(Null): Add d
    d = Empty: Add d
    d = CDate(Empty): Add d
    d = CDate(True): Add d
    d = CDate(CByte(3)): Add d
    d = CDate(2.5!): Add d
    W mLine
End Sub

Private Sub Loops()
    Dim v As Variant, d As Date, n As Long, a As Date, z As Date
    On Error GoTo Failed
    mLine = "for"
    a = #1/30/2000#: z = #2/2/2000#
    For d = a To z: Add d: Next
    Add d
    For d = z To a Step -1: Add d: Next
    Add d
    For d = #12:00:00 AM# To #12:00:00 PM# Step #3:00:00 AM#: Add d: Next
    Add d
    For v = a To z: Add v: Next
    Add v
    For v = a To z Step 1.5: Add v: Next
    Add v
    For v = 36555 To z: Add v: Next
    Add v
    For v = a To 36557: Add v: Next
    Add v
    W mLine
    mLine = "case"
    For n = 1 To 6
        d = mV(n)
        Select Case d
        Case #1/1/2000#: Add "new year"
        Case #1/1/1990# To #1/1/2010#: Add "about then"
        Case Is < 0: Add "before"
        Case 0: Add "zero"
        Case Else: Add "else"
        End Select
        Select Case mV(n)
        Case #1/1/2000#: Add "new year"
        Case #1/1/1990# To #1/1/2010#: Add "about then"
        Case Is < 0: Add "before"
        Case 0: Add "zero"
        Case Else: Add "else"
        End Select
    Next
    W mLine
    Exit Sub
Failed:
    W mLine & " failed" & Str$(Err.Number)
End Sub

Private Function Opt(Optional ByVal D As Date = #1/2/2003#, Optional E As Date) As Variant
    Opt = D + E
End Function

Private Sub ByRefDate(D As Date)
    D = D + 1
End Sub

Private Sub ByRefVar(V As Variant)
    V = V + 1
End Sub

Private Sub Places()
    Dim a(1 To 3) As Date, d As Date, v As Variant, r As Variant
    On Error Resume Next
    mLine = "places"
    Add C1: Add C2: Add C3: Add C4: Add C5
    Add Opt(): Add Opt(1, 2)
    a(2) = C1: ByRefDate a(2): Add a(2)
    d = C1: ByRefDate d: Add d
    ByRefVar d: Add d
    v = a: Add v(2)
    r = VarType(a): Add r
    r = TypeName(a): Add r
    r = LenB(a(1)): Add r
    W mLine
    mLine = "literals"
    Add #1/2/2003#: Add #2003-01-02#: Add #January 2, 2003#: Add #1/2/2003 1:30:00 PM#: Add #1:30:00 PM#: Add #13/1/2003#
    Add #12:00:00 AM#: Add #1/1/1900#: Add #1/1/100#
    W mLine
End Sub

Sub Main(): Console.Show
#If UBE Then
#Else
    Open App.Path & "\results.txt" For Output As #1
#End If
    Fill
    WithByte
    WithBoolean
    WithInteger
    WithLong
    WithSingle
    WithDouble
    WithCurrency
    WithDate
    WithString
    Operators
    Mixed
    Conversions
    Ranges
    Loops
    Places
End Sub
