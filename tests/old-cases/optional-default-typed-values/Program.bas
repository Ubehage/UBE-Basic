Option Explicit
Const K0 = "abcd"
Const K1 = 5
Const K4 As Long = 5
Const K5 As Boolean = True
Const K6 As Byte = 5
Sub P1(Optional X As Variant = 5&)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P2(Optional X As Variant = 5%)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P3(Optional X As Variant = 5!)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P4(Optional X As Variant = &HFF&)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P5(Optional X As Variant = -32768)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P6(Optional X As Variant = Not True)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P7(Optional X As Variant = True And False)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P8(Optional X As Variant = Not 5)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P9(Optional X As Variant = K4)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P10(Optional X As Variant = K4 + 1)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P11(Optional X As Variant = Not K5)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P12(Optional X As Variant = K6 + 1)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P13(Optional X As Variant = -K6)
  Console.WriteLine TypeName(X) & " " & CStr(X)
End Sub
Sub P14(Optional X As Variant = K6)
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
End Sub
