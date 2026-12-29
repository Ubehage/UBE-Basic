Attribute VB_Name = "VarDec"
Option Explicit
' Decimals in Variants: CDec, text, every operator with every pair of values, rounding, conversions, For. VB6 and UBE
' compile this same file, and their outputs are compared (vb6-lang/measure/m108-decimal holds VB6's).
Private Const LAST As Long = 24
Private mV(1 To LAST) As Variant
Private mLine As String

Private Sub W(ByVal Text As String)
#If UBE Then
    Console.WriteLine Text
#Else
    Print #1, Text
#End If
End Sub

' The text of a number with "." on every PC.
Private Function Dots(ByVal Text As String) As String
    Dim i As Long
    For i = 1 To Len(Text)
        If Mid$(Text, i, 1) = "," Then Mid$(Text, i, 1) = "."
    Next
    Dots = Text
End Function

' A Decimal from text with "." on every PC.
Private Function D(ByVal Text As String) As Variant
    Dim i As Long
#If UBE Then
#Else
    For i = 1 To Len(Text)
        If Mid$(Text, i, 1) = "." Then Mid$(Text, i, 1) = Mid$(CStr(0.5), 2, 1)
    Next
#End If
    D = CDec(Text)
End Function

Private Function Show(ByVal V As Variant) As String
    Dim s As String
    If VarType(V) = 1 Then Show = "Null": Exit Function
    If VarType(V) = 11 Then
        If V Then Show = "T" Else Show = "F"
        Exit Function
    End If
    s = V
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
    Case 10: Calc = (A = B)
    Case 11: Calc = (A < B)
    Case 12: Calc = (A >= B)
    End Select
End Function

Private Function OpName(ByVal N As Long) As String
    OpName = Trim$(Mid$("+   -   *   /   \   Mod ^   &   And =   <   >=  ", N * 4 - 3, 4))
End Function

Private Sub Fill()
    mV(1) = D("0")
    mV(2) = D("1")
    mV(3) = D("-2.5")
    mV(4) = D("0.1")
    mV(5) = D("3")
    mV(6) = D("79228162514264337593543950335")
    mV(7) = D("-79228162514264337593543950335")
    mV(8) = D("0.0000000000000000000000000001")
    mV(9) = D("12345678901234567890.123")
    mV(10) = D("1.10")
    mV(11) = D("7922816251426433759354395033.5")
    mV(12) = D("5000000000")
    mV(13) = Empty
    mV(14) = Null
    mV(15) = True
    mV(16) = CByte(200)
    mV(17) = 7
    mV(18) = 100000
    mV(19) = 0.1!
    mV(20) = 1E+30
    mV(21) = 0.1
    mV(22) = 3.3333@
    mV(23) = "5"
    mV(24) = CVErr(5)
End Sub

Private Sub Operators()
    Dim n As Long, i As Long, k As Long, r As Variant
    On Error Resume Next
    For n = 1 To 12
        For i = 1 To LAST
            mLine = OpName(n) & Str$(i) & ":"
            For k = 1 To LAST
                If i <= 12 Or k <= 12 Then r = Calc(n, mV(i), mV(k)): Add r
            Next
            W mLine
        Next
    Next
    mLine = "minus"
    For i = 1 To 12: r = -mV(i): Add r: Next
    W mLine: mLine = "not"
    For i = 1 To 12: r = Not mV(i): Add r: Next
    W mLine
End Sub

Private Sub T1(ByVal Text As String)
    Dim v As Variant
    On Error Resume Next
    mLine = "text [" & Text & "]"
    v = D(Text): Add v
    W mLine
End Sub

Private Sub Texts()
    T1 "": T1 "  12  ": T1 "abc": T1 "1.50": T1 "-0": T1 "-0.00": T1 "0.000": T1 "1E3": T1 "1.5E-3": T1 "1E28": T1 "1E29"
    T1 "1E-28": T1 "1E-29": T1 "5E-29": T1 "6E-29": T1 "1.5E-28": T1 "2.5E-28": T1 "79228162514264337593543950336"
    T1 "79228162514264337593543950335.4": T1 "79228162514264337593543950335.5": T1 "7.9228162514264337593543950336"
    T1 "1.23456789012345678901234567885": T1 "1.23456789012345678901234567895": T1 "&HFF": T1 "&HFFFFFFFF": T1 "True"
    T1 "00012.5": T1 "+4": T1 "4-": T1 "(4)": T1 "1.0000000000000000000000000000": T1 "10000000000000000000000000000"
    T1 "0.00000000000000000000000000005": T1 "0.000000000000000000000000000051": T1 "123.4560000": T1 "100": T1 "1E400"
End Sub

Private Sub Conversions()
    Dim i As Long, v As Variant, c As Currency, l As Long, n As Integer, y As Byte, f As Single, x As Double, b As Boolean, s As String
    On Error Resume Next
    For i = 1 To 12
        mLine = "to" & Str$(i) & ":"
        y = mV(i): Add y
        n = mV(i): Add n
        l = mV(i): Add l
        f = mV(i): Add f
        x = mV(i): Add x
        c = mV(i): Add c
        b = mV(i): Add b
        s = mV(i): Add s
        v = Abs(mV(i)): Add v
        v = Sgn(mV(i)): Add v
        v = Int(mV(i)): Add v
        v = Fix(mV(i)): Add v
        v = Str$(mV(i)): Add v
        mLine = mLine & " " & TypeName(mV(i)) & VarType(mV(i)) & IsNumeric(mV(i))
        W mLine
    Next
    mLine = "from": v = CDec(True): Add v
    v = CDec(CByte(200)): Add v
    v = CDec(-32768): Add v
    v = CDec(1.5!): Add v
    v = CDec(0.1!): Add v
    v = CDec(1 / 3): Add v
    v = CDec(1E+28): Add v
    v = CDec(1E+29): Add v
    v = CDec(1E-20): Add v
    v = CDec(1E-28): Add v
    v = CDec(1.23456789E-20): Add v
    v = CDec(1E-30): Add v
    v = CDec(3.3333@): Add v
    v = CDec(3@): Add v
    v = CDec(0.5@): Add v
    v = CDec(100#): Add v
    v = CDec(1234567.891): Add v
    v = CDec(123456789012345678#): Add v
    v = CDec(16777216!): Add v
    v = CDec(33554433!): Add v
    v = CDec(Empty): Add v
    v = CDec(Null): Add v
    v = CDec(CVErr(5)): Add v
    W mLine
    mLine = "halves"
    l = D("2.5"): Add l
    l = D("3.5"): Add l
    l = D("-2.5"): Add l
    l = D("2147483647.5"): Add l
    l = D("2147483647.4"): Add l
    l = D("-2147483648.5"): Add l
    l = D("-2147483649"): Add l
    c = D("0.00005"): Add c
    c = D("0.00015"): Add c
    c = D("922337203685477.5807"): Add c
    c = D("922337203685477.5808"): Add c
    c = D("-922337203685477.5808"): Add c
    c = D("-922337203685477.5809"): Add c
    v = Int(CDec(D("-1.1"))): Add v
    v = Fix(CDec(D("-1.1"))): Add v
    v = Int(CDec(D("1.10"))): Add v
    v = Int(CDec(D("-3.00"))): Add v
    W mLine
End Sub

' The digits of quotients, products and sums that do not fit.
Private Sub Digits()
    Dim i As Long, a As Variant, b As Variant, r As Variant, k As Long
    On Error Resume Next
    a = D("1"): b = D("7")
    For i = 1 To 60
        mLine = "digits" & Str$(i) & ":"
        r = a / b: Add r
        r = b / a: Add r
        r = a * b: Add r
        r = a + b / D("1000"): Add r
        r = a - b * D("0.001"): Add r
        W mLine
        a = a * D("7.31") + D("0.17")
        b = b * D("3.7") - D("0.013")
        If i Mod 11 = 0 Then a = a / D("1234567.89"): b = b / D("98765.4321")
    Next
    Err.Clear
    ' exact quotients keep no trailing zeros
    mLine = "exact"
    For i = 1 To 20
        r = D("100") / i: Add r
        r = D("1.00") * i: Add r
    Next
    W mLine
End Sub

Private Sub Loops()
    Dim v As Variant, w1 As Variant, n As Long
    On Error GoTo Failed
    mLine = "for"
    For v = D("0") To 1 Step D("0.25"): Add v: Next
    Add v
    For v = 1 To D("3"): Add v: Next
    Add v
    For v = D("1") To D("0") Step D("-0.5"): Add v: Next
    Add v
    For v = D("1") To 2.5 Step 0.5: Add v: Next
    Add v
    For v = 1@ To 2 Step D("0.5"): Add v: Next
    Add v
    W mLine
    mLine = "case"
    For n = 1 To 5
        w1 = D("0.5") * n
        Select Case w1
        Case D("0.5"): Add "half"
        Case 1 To 1.5: Add "one"
        Case Is > 2.4: Add "more"
        Case Else: Add "else"
        End Select
    Next
    If D("0") Then Add "zero true" Else Add "zero false"
    If D("0.0001") Then Add "small true"
    If Not D("0") = 0 Then Add "wrong"
    W mLine
    Exit Sub
Failed:
    W mLine & " failed" & Str$(Err.Number)
End Sub

Sub Main(): Console.Show
#If UBE Then
#Else
    Open App.Path & "\results.txt" For Output As #1
#End If
    Fill
    Operators
    Texts
    Conversions
    Digits
    Loops
End Sub
