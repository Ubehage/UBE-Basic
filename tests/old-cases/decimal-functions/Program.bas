'\, Mod, ^, Fix, Int, Abs, Sgn, Round, the logic operators and Format of a Decimal (0.0.273), on 23 values: halves,
'negatives, 28 places, the edges of a Long and the largest Decimal.
Option Explicit

'Returns text as a Decimal.
Function D(ByVal T As String) As Variant
  D = CDec(T)
End Function

'Returns a Decimal's scale (" s2"), "" for another type.
Function Scl(V As Variant) As String
  If (VarType(V) <> 14) Then Exit Function
  Scl = " s" & PeekByte(VarPtr(V) + 2)
End Function

'Writes a value with its VarType (and its scale when it is a Decimal).
Sub Show(ByVal Label As String, V As Variant)
  Console.WriteLine Label & " " & VarType(V) & " " & CStr(V) & Scl(V)
End Sub

'Writes what one operation or function gives for A, or its error.
Sub Try(ByVal Label As String, ByVal Which As String, A As Variant)
  Dim R As Variant
  On Error Resume Next
  Select Case Which
    Case "\2": R = A \ 2
    Case "\-3": R = A \ -3
    Case "2\": R = 2 \ A
    Case "\d": R = A \ D("2.5")
    Case "mod2": R = A Mod 2
    Case "mod-3": R = A Mod -3
    Case "modd": R = A Mod D("2.5")
    Case "100mod": R = 100 Mod A
    Case "^2": R = A ^ 2
    Case "^.5": R = A ^ 0.5
    Case "2^": R = 2 ^ A
    Case "fix": R = Fix(A)
    Case "int": R = Int(A)
    Case "abs": R = Abs(A)
    Case "sgn": R = Sgn(A)
    Case "neg": R = -A
    Case "round": R = Round(A)
    Case "round1": R = Round(A, 1)
    Case "round2": R = Round(A, 2)
    Case "round27": R = Round(A, 27)
    Case "and": R = A And 6
    Case "or": R = A Or 1
    Case "xor": R = A Xor 3
    Case "not": R = Not A
    Case "eqv": R = A Eqv 5
    Case "imp": R = A Imp 0
    Case "andl": R = A And 6&
    Case "fmt": R = Format(A)
    Case "fmt2": R = Format(A, "0.00")
    Case "fmtg": R = Format(A, "#,##0.###")
    Case "fmte": R = Format(A, "0.000E+00")
    Case "fmtp": R = Format(A, "0%")
    Case "fmt30": R = Format(A, "0.000000000000000000000000000000")
    Case "fmtgen": R = Format(A, "General Number")
    Case "fmtcur": R = Format(A, "Fixed")
  End Select
  If (Err.Number <> 0) Then
    Console.WriteLine Label & " " & Which & " err " & Err.Number
    Err.Clear
  Else
    Show Label & " " & Which, R
  End If
End Sub

'Writes every operation and function for A.
Sub All(ByVal Label As String, A As Variant)
  Dim Ops As Variant
  Dim I As Long
  Ops = Array("\2", "\-3", "2\", "\d", "mod2", "mod-3", "modd", "100mod", "^2", "^.5", "2^", "fix", "int", "abs", "sgn", "neg", "round", "round1", "round2", "round27", "and", "or", "xor", "not", "eqv", "imp", "andl", "fmt", "fmt2", "fmtg", "fmte", "fmtp", "fmt30", "fmtgen", "fmtcur")
  For I = LBound(Ops) To UBound(Ops)
    Try Label, Ops(I), A
  Next I
End Sub

'Runs every check.
Sub Main()
  Console.Show
  All "2.5", D("2.5")
  All "-2.5", D("-2.5")
  All "3.5", D("3.5")
  All "7.9", D("7.9")
  All "-7.9", D("-7.9")
  All "0.5", D("0.5")
  All "-0.5", D("-0.5")
  All "0", D("0")
  All "1.25", D("1.25")
  All "1.235", D("1.235")
  All "1.245", D("1.245")
  All "tiny", D("0.0000000000000000000000000001")
  All "t15", D("0.0000000000000000000000000015")
  All "big", D("12345678901234567890.5")
  All "l2", D("2147483647.5")
  All "l3", D("2147483648.5")
  All "l4", D("-2147483648.5")
  All "l5", D("-2147483649.5")
  All "max", D("79228162514264337593543950335")
  All "-max", D("-79228162514264337593543950335")
  All "m1", D("7922816251426433759354395033.5")
  All "frac", D("0.1234567890123456789012345678")
  All "whole", D("1000")
End Sub
