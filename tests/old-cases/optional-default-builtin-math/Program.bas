Option Explicit
Const K0 = "abcd"
Const K1 = 5
Const K4 As Long = 5
Const K5 As Boolean = True
Const K6 As Byte = 5
Sub P1(Optional X As Variant = Abs(True))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P2(Optional X As Variant = Abs(-2))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P3(Optional X As Variant = Abs(-40000))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P4(Optional X As Variant = Abs(#1/2/2000#))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P5(Optional X As Variant = Fix(2.5@))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P6(Optional X As Variant = Int(CCur(2.5)))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P7(Optional X As Variant = Fix(-2.5!))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P8(Optional X As Variant = Fix(True))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P9(Optional X As Variant = Fix(-0.5))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P10(Optional X As Variant = Int(-0.5))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P11(Optional X As Variant = Int(5))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P12(Optional X As Variant = Int(40000))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P13(Optional X As Variant = Fix(#1/2/2000 12:00:00 PM#))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P14(Optional X As Variant = Int(#1/2/2000 12:00:00 PM#))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P15(Optional X As Variant = Int(-2.5@))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P16(Optional X As Variant = Fix(-2.5@))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P17(Optional X As Variant = Sgn(2.5))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P18(Optional X As Variant = Sgn(-2.5@))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P19(Optional X As Variant = Sgn(#1/2/2000#))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P20(Optional X As Variant = Sgn(True))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P21(Optional X As Variant = Sgn(0))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P22(Optional X As Variant = CInt(32767) + 1)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P23(Optional X As Variant = Abs(CInt(-32768)))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub Main()
  Console.Show
  P1
  P2
  P3
  P4
  P5
  P6
  P7
  P8
  P9
  P10
  P11
  P12
  P13
  P14
  P15
  P16
  P17
  P18
  P19
  P20
  P21
  P22
  P23
End Sub
