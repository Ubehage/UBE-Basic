Option Explicit
Const A As String = 1 / 3
Const B As String = 1E+20
Const C As String = 2.5@
Const D As String = 0.1!
Const E As String = -0.000001
Const F As String = False
Const G As String = 5 + 2
Const H As String = 1E+15
Const I As String = 123456789012345#
Const J As String = 0.000000000000001
Const K As String = 1.5E-15
Const L As String = 2 ^ -3
Const M As String = 3.4028234E+38!
Const N As String = 4.94065645841247E-324
Const O As String = 1.7976931348623157E+308
Const P As String = 999999999999999.5
Const Q As String = 0.1 + 0.2
Const R As String = -123.456@
Const T As String = 9223372036854775807
Const U As String = True
Const V As String = 1E-05
Const W As String = 100000000000000#
Const X As String = 1.5E+300 * 1E+8
Const Y As String = 0.30000001!
Const Z As String = -0#
Const J1 = "x" & 1.5
Const J2 = 0.5! & "y"
Const J3 = 1.5 & 2
Const J4 = "q" & 1 / 3 & "|" & 2.5@ & True

Sub Show(ByVal Name As String, ByVal Value As String, ByVal Runtime As String)
  Console.WriteLine Name & " " & Value & " " & CStr(Value = Runtime)
End Sub

Sub Main()
  Dim Dv As Double
  Dim Sv As Single
  Dim Cv As Currency
  Console.Show
  Dv = 1: Dv = Dv / 3: Show "A", A, CStr(Dv)
  Dv = 1E+20: Show "B", B, CStr(Dv)
  Cv = 2.5@: Show "C", C, CStr(Cv)
  Sv = 0.1!: Show "D", D, CStr(Sv)
  Dv = -0.000001: Show "E", E, CStr(Dv)
  Show "F", F, CStr(False)
  Show "G", G, CStr(7)
  Dv = 1E+15: Show "H", H, CStr(Dv)
  Dv = 123456789012345#: Show "I", I, CStr(Dv)
  Dv = 0.000000000000001: Show "J", J, CStr(Dv)
  Dv = 1.5E-15: Show "K", K, CStr(Dv)
  Dv = 2: Dv = Dv ^ -3: Show "L", L, CStr(Dv)
  Sv = 3.4028234E+38!: Show "M", M, CStr(Sv)
  Dv = 4.94065645841247E-324: Show "N", N, CStr(Dv)
  Dv = 1.7976931348623157E+308: Show "O", O, CStr(Dv)
  Dv = 999999999999999.5: Show "P", P, CStr(Dv)
  Dv = 0.1: Dv = Dv + 0.2: Show "Q", Q, CStr(Dv)
  Cv = -123.456@: Show "R", R, CStr(Cv)
  Show "T", T, CStr(9223372036854775807)
  Show "U", U, CStr(True)
  Dv = 1E-05: Show "V", V, CStr(Dv)
  Dv = 100000000000000#: Show "W", W, CStr(Dv)
  Dv = 1.5E+300: Dv = Dv * 1E+8: Show "X", X, CStr(Dv)
  Sv = 0.30000001!: Show "Y", Y, CStr(Sv)
  Dv = -0#: Show "Z", Z, CStr(Dv)
  Show "J1", J1, "x" & CStr(1.5)
  Show "J2", J2, "0.5y"
  Show "J3", J3, "1.52"
  Dv = 1: Dv = Dv / 3: Show "J4", J4, "q" & CStr(Dv) & "|2.5True"
End Sub
