Option Explicit
'Int, Fix, Abs, Sgn, Round and CCur of a Currency, and the conversions of one (VB6, measured 2026-12-11).
Dim Mx As Currency
Dim Mn As Currency

Sub Show(ByVal Title As String, ByVal C As Currency)
  Console.WriteLine Title & " = " & C
End Sub

Sub Main()
  Console.Show
  Dim C As Currency
  Dim I As Integer
  Dim N As Long
  Mx = 922337203685477.5807@
  Mn = -Mx - 0.0001@
  On Error Resume Next
  Show "Int(1.5)", Int(1.5@): Show "Int(-1.5)", Int(-1.5@): Show "Int(-0.0001)", Int(-0.0001@): Show "Int(2)", Int(2@)
  Show "Fix(-1.9999)", Fix(-1.9999@): Show "Fix(1.9999)", Fix(1.9999@): Show "Fix(-0.0001)", Fix(-0.0001@)
  Show "Abs(-2.5)", Abs(-2.5@): Show "Abs(2.5)", Abs(2.5@)
  Console.WriteLine "Sgn(-0.0001) = " & Sgn(-0.0001@): Console.WriteLine "Sgn(0) = " & Sgn(0@): Console.WriteLine "Sgn(7) = " & Sgn(7@)
  Show "Int(Mx)", Int(Mx): Show "Fix(Mx)", Fix(Mx): Show "Fix(Mn)", Fix(Mn): Show "Int(Mn+1)", Int(Mn + 1)
  C = 7: Err.Clear: C = Int(Mn): Console.WriteLine "Int(Mn) " & C & " err " & Err.Number
  C = 7: Err.Clear: C = Abs(Mn): Console.WriteLine "Abs(Mn) " & C & " err " & Err.Number
  C = 7: Err.Clear: C = Abs(Mx): Console.WriteLine "Abs(Mx) " & C & " err " & Err.Number
  C = 7: Err.Clear: C = Int(-922337203685477.0001@): Console.WriteLine "Int(-...477.0001) " & C & " err " & Err.Number
  Show "Round(2.5)", Round(2.5@): Show "Round(3.5)", Round(3.5@): Show "Round(-2.5)", Round(-2.5@): Show "Round(-3.5)", Round(-3.5@)
  Show "Round(2.4999)", Round(2.4999@): Show "Round(-0.5)", Round(-0.5@)
  Show "Round(2.345,2)", Round(2.345@, 2): Show "Round(2.355,2)", Round(2.355@, 2): Show "Round(-2.345,2)", Round(-2.345@, 2): Show "Round(-2.355,2)", Round(-2.355@, 2)
  Show "Round(1.2345,3)", Round(1.2345@, 3): Show "Round(1.2355,3)", Round(1.2355@, 3): Show "Round(1.2346,3)", Round(1.2346@, 3)
  Show "Round(0.05,1)", Round(0.05@, 1): Show "Round(0.15,1)", Round(0.15@, 1): Show "Round(0.25,1)", Round(0.25@, 1): Show "Round(-0.05,1)", Round(-0.05@, 1)
  Show "Round(1.2345,4)", Round(1.2345@, 4): Show "Round(1.2345,5)", Round(1.2345@, 5): Show "Round(1.2345,22)", Round(1.2345@, 22)
  C = 7: Err.Clear: C = Round(1.2345@, 23): Console.WriteLine "Round(,23) " & C & " err " & Err.Number
  C = 7: Err.Clear: C = Round(1.2345@, 2147483647): Console.WriteLine "Round(,2147483647) " & C & " err " & Err.Number
  C = 7: Err.Clear: C = Round(1.2345@, -1): Console.WriteLine "Round(,-1) " & C & " err " & Err.Number
  C = 7: Err.Clear: C = Round(Mx): Console.WriteLine "Round(Mx) " & C & " err " & Err.Number
  C = 7: Err.Clear: C = Round(Mn): Console.WriteLine "Round(Mn) " & C & " err " & Err.Number
  C = 7: Err.Clear: C = Round(Mx, 3): Console.WriteLine "Round(Mx,3) " & C & " err " & Err.Number
  C = 7: Err.Clear: C = Round(Mn, 3): Console.WriteLine "Round(Mn,3) " & C & " err " & Err.Number
  C = 7: Err.Clear: C = Round(Mx, 1): Console.WriteLine "Round(Mx,1) " & C & " err " & Err.Number
  Show "Round(Mx,2)", Round(Mx, 2)
  Show "Round(2.345,2.5)", Round(2.345@, 2.5): Show "Round(2.345,1.5@)", Round(2.345@, 1.5@)
  Show "CCur(1.23456)", CCur(1.23456): Show "CCur(""1.5"")", CCur("1.5"): Show "CCur(True)", CCur(True): Show "CCur(5)", CCur(5)
  Show "CCur(2.5!)", CCur(2.5!): Show "CCur(0.00005)", CCur(0.00005): Show "CCur(0.00015)", CCur(0.00015): Show "CCur(&H7FFFFFFF)", CCur(&H7FFFFFFF)
  Show "CCur(1.5@)", CCur(1.5@): Show "CCur("" 2.25 "")", CCur(" 2.25 ")
  C = 7: Err.Clear: C = CCur(1E+20): Console.WriteLine "CCur(1E20) " & C & " err " & Err.Number
  C = 7: Err.Clear: C = CCur("abc"): Console.WriteLine "CCur(abc) " & C & " err " & Err.Number
  C = 7: Err.Clear: C = CCur("1E+20"): Console.WriteLine "CCur(""1E20"") " & C & " err " & Err.Number
  Console.WriteLine "CDbl(1.5@) = " & CDbl(1.5@): Console.WriteLine "CSng(0.1@) = " & CSng(0.1@)
  Console.WriteLine "CInt(2.5@) = " & CInt(2.5@): Console.WriteLine "CInt(3.5@) = " & CInt(3.5@): Console.WriteLine "CInt(-2.5@) = " & CInt(-2.5@)
  Console.WriteLine "CLng(2.5@) = " & CLng(2.5@): Console.WriteLine "CLng(-3.5@) = " & CLng(-3.5@)
  Console.WriteLine "CInt(32767.4999@) = " & CInt(32767.4999@)
  I = 7: Err.Clear: I = CInt(32767.5@): Console.WriteLine "CInt(32767.5) " & I & " err " & Err.Number
  Console.WriteLine "CStr(CCur(1/3)) = " & CStr(CCur(1 / 3))
  Console.WriteLine "Int(1.5@)*1.5 = " & (Int(1.5@) * 1.5)
  Console.WriteLine "Abs(-1.5@)+1 = " & (Abs(-1.5@) + 1)
  Console.WriteLine "Round(2.5@)+1 = " & (Round(2.5@) + 1)
  Console.WriteLine "Int(""2.5"") = " & Int("2.5")
  'The results' types: a Currency keeps 1.5 + 0.00001 at 1.5, a Double would not; Sgn gives an Integer.
  Console.WriteLine "types " & (Int(1.5@) + 0.00001) & " " & (Fix(1.5@) + 0.00001) & " " & (Abs(1.5@) + 0.00001) & " " & (Round(1.5@, 1) + 0.00001) & " " & (CCur(1.5) + 0.00001)
  I = 7: Err.Clear: I = Sgn(7@) + 32767: Console.WriteLine "Sgn+32767 " & I & " err " & Err.Number
  'Many values against a plain loop: Int, Fix and Round of every 1/10000th from -2.0001 to 2.0001.
  C = -2.0001@
  N = 0
  Do While C <= 2.0001@
    If (Fix(C) <> CheckFix(C)) Or (Int(C) <> CheckInt(C)) Or (Round(C, 2) <> CheckRound2(C)) Then
      Console.WriteLine "differs at " & C
      N = N + 1
    End If
    C = C + 0.0001@
  Loop
  Console.WriteLine "loop " & N
End Sub

'Fix by counting: the whole number next to C toward 0.
Function CheckFix(ByVal C As Currency) As Currency
  Dim W As Currency
  If C >= 0 Then
    Do While W + 1 <= C
      W = W + 1
    Loop
  Else
    Do While W - 1 >= C
      W = W - 1
    Loop
  End If
  CheckFix = W
End Function

'Int by counting: the largest whole number not above C.
Function CheckInt(ByVal C As Currency) As Currency
  Dim W As Currency
  W = -3
  Do While W + 1 <= C
    W = W + 1
  Loop
  CheckInt = W
End Function

'Round to 2 places by counting: the nearest hundredth, a half to the even one.
Function CheckRound2(ByVal C As Currency) As Currency
  Dim W As Currency
  W = -3
  Do While W + 0.01@ <= C
    W = W + 0.01@
  Loop
  If (C - W) > 0.005@ Then
    W = W + 0.01@
  ElseIf (C - W) = 0.005@ Then
    If (CLng(W * 100) Mod 2) <> 0 Then W = W + 0.01@
  End If
  CheckRound2 = W
End Function
