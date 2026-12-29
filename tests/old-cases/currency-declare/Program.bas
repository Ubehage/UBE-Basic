Declare Function VarCyMul Lib "oleaut32" (ByVal Left As Currency, ByVal Right As Currency, ByRef Result As Currency) As Long
Declare Function VarCyAdd Lib "oleaut32" (ByVal Left As Currency, ByVal Right As Currency, ByRef Result As Currency) As Long
Declare Function VarCyFromR8 Lib "oleaut32" (ByVal Value As Double, ByRef Result As Currency) As Long
Declare Function VarR8FromCy Lib "oleaut32" (ByVal Value As Currency, ByRef Result As Double) As Long
Declare Function VarCyRound Lib "oleaut32" (ByVal Value As Currency, ByVal Places As Long, ByRef Result As Currency) As Long
Declare Function VarCyCmp Lib "oleaut32" (ByVal Left As Currency, ByVal Right As Currency) As Long
Sub Main()
  Console.Show
  Dim C As Currency, X As Double, H As Long
  H = VarCyMul(1.0001, 1.0001, C): Console.WriteLine "mul " & H & " " & C
  H = VarCyMul(-30370004.9997@, -30370004.9997@, C): Console.WriteLine "mul big " & H & " " & C
  H = VarCyAdd(922337203685477.5807@, -0.5807@, C): Console.WriteLine "add " & H & " " & C
  H = VarCyFromR8(1.23456, C): Console.WriteLine "fromr8 " & H & " " & C
  H = VarCyFromR8(-2.5, C): Console.WriteLine "fromr8 " & H & " " & C
  H = VarR8FromCy(0.0001@, X): Console.WriteLine "r8 " & H & " " & X
  H = VarCyRound(2.345@, 2, C): Console.WriteLine "round " & H & " " & C
  Console.WriteLine "cmp " & VarCyCmp(1.5, 2) & " " & VarCyCmp(2, 2) & " " & VarCyCmp(-1, -2)
End Sub
