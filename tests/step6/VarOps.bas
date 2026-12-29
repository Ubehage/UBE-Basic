Attribute VB_Name = "VarOps"
Option Explicit
' The operators on Variants: every operator with every pair of 27 values, and typed operands beside Variants. VB6 and
' UBE compile this same file (with Thing.cls), and their outputs are compared (vb6-lang/measure/m106-variant-operators
' holds VB6's).
' A line is an operator and its left value, then the results for every right value: a letter for the type and the value,
' or e and the error.
Private Const LAST As Long = 27
Private mV(1 To LAST) As Variant
Private mLine As String

Private Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

' The text of a number or String with "." on every PC.
Private Function Dots(ByVal Text As String) As String
    Dim i As Long
    For i = 1 To Len(Text)
        If Mid$(Text, i, 1) = "," Then Mid$(Text, i, 1) = "."
    Next
    Dots = Text
End Function

Private Function Show(ByVal V As Variant) As String
    Dim d As Double, c As Currency, s As String
    Select Case VarType(V)
    Case 0: Show = "Empty"
    Case 1: Show = "Null"
    Case 2: d = V: Show = "I" & Dots(CStr(d))
    Case 3, 20: d = V: Show = "L" & Dots(CStr(d))
    Case 4: d = V: Show = "F" & Dots(CStr(CSng(d)))
    Case 5: d = V: Show = "D" & Dots(CStr(d))
    Case 6: c = V: Show = "C" & Dots(CStr(c))
    Case 8: s = V: Show = "[" & Dots(s) & "]"
    Case 11: If V Then Show = "T" Else Show = "F"
    Case 17: d = V: Show = "Y" & Dots(CStr(d))
    Case Else: Show = "?" & CStr(VarType(V))
    End Select
End Function

Private Sub Add(ByVal V As Variant)
    If Err.Number <> 0 Then
        mLine = mLine & " e" & Err.Number
        Err.Clear
    Else
        mLine = mLine & " " & Show(V)
    End If
End Sub

Private Function Calc(ByVal N As Long, A As Variant, B As Variant) As Variant
    Select Case N
    Case 1: Calc = A + B
    Case 2: Calc = A - B
    Case 3: Calc = A * B
    Case 4: Calc = A / B
    Case 5: Calc = A \ B
    Case 6: Calc = A Mod B
    Case 7: Calc = A ^ B
    Case 8: Calc = A & B
    Case 9: Calc = A And B
    Case 10: Calc = A Or B
    Case 11: Calc = A Xor B
    Case 12: Calc = A Eqv B
    Case 13: Calc = A Imp B
    Case 14: Calc = (A = B)
    Case 15: Calc = (A <> B)
    Case 16: Calc = (A < B)
    Case 17: Calc = (A > B)
    Case 18: Calc = (A <= B)
    Case 19: Calc = (A >= B)
    Case 20: Calc = A Like B
    End Select
End Function

Private Function OpName(ByVal N As Long) As String
    OpName = Trim$(Mid$("+   -   *   /   \   Mod ^   &   And Or  Xor Eqv Imp =   <>  <   >   <=  >=  Like", N * 4 - 3, 4))
End Function

Private Sub Fill()
    Dim t As New Thing
    mV(1) = Empty
    mV(2) = Null
    mV(3) = True
    mV(4) = False
    mV(5) = CByte(0)
    mV(6) = CByte(200)
    mV(7) = 7
    mV(8) = CInt(-32768)
    mV(9) = 0
    mV(10) = 100000
    mV(11) = CLng(-2147483647) - 1
    mV(12) = 2147483647
    mV(13) = 2.5!
    mV(14) = 3E+38!
    mV(15) = -0.5
    mV(16) = 1E+300
    mV(17) = 3.3333@
    mV(18) = CCur("922337203685477")
    mV(19) = "5"
    mV(20) = "abc"
    mV(21) = ""
    mV(22) = "True"
    mV(23) = CVErr(5)
    t.Value = 3
    Set mV(24) = t
    mV(25) = 0.1!
    mV(26) = 0.1
    mV(27) = "-3"
End Sub

Private Sub Unary()
    Dim i As Long, r As Variant
    On Error Resume Next
    mLine = "minus"
    For i = 1 To LAST
        r = -mV(i): Add r
    Next
    W mLine: mLine = "Not"
    For i = 1 To LAST
        r = Not mV(i): Add r
    Next
    W mLine: mLine = "plus"
    For i = 1 To LAST
        r = +mV(i): Add r
    Next
    W mLine
End Sub

' Typed operands beside a Variant.
Private Sub Typed()
    Dim i As Long, k As Long, r As Variant
    Dim ti As Integer, tl As Long, ty As Byte, tb As Boolean, tf As Single, td As Double, tc As Currency, ts As String, tx As String, te As String
    ti = 5: tl = 5: ty = 5: tb = True: tf = 0.1!: td = 0.1: tc = 5: ts = "5": tx = "abc"
    On Error Resume Next
    For i = 1 To LAST
        mLine = "typed" & Str$(i) & " =": r = (mV(i) = ti): Add r
        r = (mV(i) = tl): Add r
        r = (mV(i) = ty): Add r
        r = (mV(i) = tb): Add r
        r = (mV(i) = tf): Add r
        r = (mV(i) = td): Add r
        r = (mV(i) = tc): Add r
        r = (mV(i) = ts): Add r
        r = (mV(i) = tx): Add r
        r = (mV(i) = te): Add r
        r = (mV(i) = 5): Add r
        r = (mV(i) = "5"): Add r
        mLine = mLine & " <": r = (mV(i) < ti): Add r
        r = (mV(i) < tl): Add r
        r = (mV(i) < ty): Add r
        r = (mV(i) < tb): Add r
        r = (mV(i) < tf): Add r
        r = (mV(i) < td): Add r
        r = (mV(i) < tc): Add r
        r = (mV(i) < ts): Add r
        r = (mV(i) < tx): Add r
        r = (mV(i) < te): Add r
        W mLine
        mLine = "typed" & Str$(i) & " left <": r = (ti < mV(i)): Add r
        r = (tb < mV(i)): Add r
        r = (td < mV(i)): Add r
        r = (tc < mV(i)): Add r
        r = (ts < mV(i)): Add r
        r = (tx < mV(i)): Add r
        r = (te < mV(i)): Add r
        mLine = mLine & " +": r = mV(i) + ti: Add r
        r = mV(i) + tb: Add r
        r = mV(i) + ts: Add r
        r = ts + mV(i): Add r
        r = tc + mV(i): Add r
        r = tl * mV(i): Add r
        r = ty - mV(i): Add r
        r = tf / mV(i): Add r
        r = ts & mV(i): Add r
        r = mV(i) & ti & tb: Add r
        r = mV(i) And ti: Add r
        r = mV(i) Or tb: Add r
        W mLine
    Next
End Sub

' Text in a Variant beside a typed number, and the other way round.
Private Sub Texts()
    Dim i As Long, v As Variant, r As Variant, t As String
    Dim ti As Integer, tl As Long, ty As Byte, tb As Boolean, tf As Single, td As Double, tc As Currency
    ti = 5: tl = 5: ty = 5: tb = True: tf = 5: td = 5: tc = 5
    On Error Resume Next
    For i = 1 To 14
        t = Trim$(Mid$("10  05   5  5E0 1E99xyz -1  1   0   &H5 300 1E40TrueFalse-9E9", i * 4 - 3, 4))
        If i = 13 Then t = "False"
        If i = 14 Then t = "-9E99"
        If i = 3 Then t = " 5 "
        v = t
        mLine = "text [" & t & "] =": r = (v = ti): Add r
        r = (v = tl): Add r
        r = (v = ty): Add r
        r = (v = tb): Add r
        r = (v = tf): Add r
        r = (v = td): Add r
        r = (v = tc): Add r
        mLine = mLine & " <": r = (v < ti): Add r
        r = (v < tl): Add r
        r = (v < ty): Add r
        r = (v < tb): Add r
        r = (v < tf): Add r
        r = (v < td): Add r
        r = (v < tc): Add r
        mLine = mLine & " >": r = (ti > v): Add r
        r = (tb > v): Add r
        r = (tc > v): Add r
        r = (v > ti + 1): Add r
        r = (v > 5): Add r
        r = (v > CVar(5)): Add r
        W mLine
        mLine = "number [" & t & "] =": v = ti: r = (v = t): Add r
        v = td: r = (v = t): Add r
        v = tc: r = (v = t): Add r
        v = 10: r = (v = t): Add r
        r = (v < t): Add r
        r = (t < v): Add r
        r = (v < t & ""): Add r
        W mLine
    Next
End Sub

Sub Main(): Console.Show
    Dim n As Long, i As Long, k As Long, r As Variant
#If UBE Then
#Else
    Open App.Path & "\results.txt" For Output As #1
#End If
    Fill
    On Error Resume Next
    For n = 1 To 20
        For i = 1 To LAST
            mLine = OpName(n) & Str$(i) & ":"
            For k = 1 To LAST
                r = Calc(n, mV(i), mV(k)): Add r
            Next
            W mLine
        Next
    Next
    Unary
    Typed
    Texts
End Sub
