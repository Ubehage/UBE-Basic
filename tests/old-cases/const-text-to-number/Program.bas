Option Explicit
Const L1 As Long = " 7 "
Const L2 As Long = "&H10"
Const L3 As Long = "1e3"
Const L4 As Long = "2.5"
Const L5 As Long = "-3.5"
Const L6 As Long = "+ 4"
Const L7 As Long = "5" & "1"
Const L8 As Long = "&o17&"
Const I1 As Integer = "&HFFFF"
Const Y1 As Byte = "255"
Const Q1 As LongLong = "9223372036854775807"
Const Q2 As LongLong = "-&H7FFFFFFFFFFFFFFF"
Const B1 As Boolean = "1"
Const B2 As Boolean = "false"
Const B3 As Boolean = " True "
Const B4 As Boolean = "0.4"
Const C1 As Currency = "3"
Const C2 As Currency = "0.00025"
Const C3 As Currency = "-1.23456"
Const D1 As Double = "2.5"
Const D2 As Double = "1E-400"
Const D3 As Double = "0.1"
Const D4 As Double = ".5"
Const D5 As Double = "5."
Const D6 As Double = "&HFFFF"
Const F1 As Single = "0.1"
Const F2 As Single = "16777217"
Sub Main()
  Dim L As Long, I As Integer, Y As Byte, Q As LongLong, B As Boolean, C As Currency, D As Double, F As Single
  Console.Show
  L = " 7 ": Console.WriteLine L1 & " " & L
  L = "&H10": Console.WriteLine L2 & " " & L
  L = "1e3": Console.WriteLine L3 & " " & L
  L = "2.5": Console.WriteLine L4 & " " & L
  L = "-3.5": Console.WriteLine L5 & " " & L
  L = "+ 4": Console.WriteLine L6 & " " & L
  L = "51": Console.WriteLine L7 & " " & L
  L = "&o17&": Console.WriteLine L8 & " " & L
  I = "&HFFFF": Console.WriteLine I1 & " " & I
  Y = "255": Console.WriteLine Y1 & " " & Y
  Q = "9223372036854775807": Console.WriteLine Q1 & " " & Q
  Q = "-&H7FFFFFFFFFFFFFFF": Console.WriteLine Q2 & " " & Q
  B = "1": Console.WriteLine B1 & " " & B
  B = "false": Console.WriteLine B2 & " " & B
  B = " True ": Console.WriteLine B3 & " " & B
  B = "0.4": Console.WriteLine B4 & " " & B
  C = "3": Console.WriteLine C1 & " " & C
  C = "0.00025": Console.WriteLine C2 & " " & C
  C = "-1.23456": Console.WriteLine C3 & " " & C
  D = "2.5": Console.WriteLine D1 & " " & D
  D = "1E-400": Console.WriteLine D2 & " " & D
  D = "0.1": Console.WriteLine D3 & " " & D & " " & (D3 = D)
  D = ".5": Console.WriteLine D4 & " " & D
  D = "5.": Console.WriteLine D5 & " " & D
  D = "&HFFFF": Console.WriteLine D6 & " " & D
  F = "0.1": Console.WriteLine F1 & " " & F & " " & (F1 = F)
  F = "16777217": Console.WriteLine F2 & " " & F & " " & (F2 = F)
  Console.WriteLine VarType(L1) & " " & VarType(B1) & " " & VarType(C1) & " " & VarType(D1) & " " & VarType(F1) & " " & VarType(Q1)
End Sub
