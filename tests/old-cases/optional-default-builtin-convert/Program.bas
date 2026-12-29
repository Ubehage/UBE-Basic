Option Explicit
Const K0 = "abcd"
Const K1 = 5
Const K4 As Long = 5
Const K5 As Boolean = True
Const K6 As Byte = 5
Sub P1(Optional X As Variant = CLng("12"))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P2(Optional X As Variant = CDate("2000-01-02"))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P3(Optional X As Variant = CBool("True"))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P4(Optional X As Variant = CByte(2) + 1)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P5(Optional X As Variant = CInt(2) + CLng(3))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P6(Optional X As Variant = -CByte(2))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P7(Optional X As Variant = CVar("x"))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P8(Optional X As Variant = CVar(2.5@))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P9(Optional X As Variant = CVar(True))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P10(Optional X As Variant = CVar(40000))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P11(Optional X As Variant = Not CBool(0))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P12(Optional X As Variant = -CBool(1))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P13(Optional X As Variant = CBool(1) And 5)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P14(Optional X As Variant = CByte(True))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P15(Optional X As Variant = CInt(3.5))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P16(Optional X As Variant = CLng(-2.5))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P17(Optional X As Variant = CDate(2.5))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P18(Optional X As Variant = CDate(2.5@))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P19(Optional X As Variant = CDbl(2.5@))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P20(Optional X As Variant = CStr(True))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P21(Optional X As Variant = CStr(#1/2/2000#))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P22(Optional X As Variant = CStr(-2))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P23(Optional X As Variant = CStr(CSng(0.1)))
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P24(Optional X As Variant = CStr(0.1))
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
  P24
End Sub
