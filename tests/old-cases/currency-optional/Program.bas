Sub S(Optional ByVal C As Currency, Optional ByRef D As Currency)
  Console.WriteLine "S " & C & " " & D
End Sub
Function Acc(ByVal C As Currency) As Currency
  Static Total As Currency
  Total = Total + C
  Acc = Total
End Function
Sub Main()
  Console.Show
  Dim C As Currency, D As Currency, I As Long
  S
  S 1.5
  S D:=2.25
  S , C
  Console.WriteLine Acc(0.1) & " " & Acc(0.2) & " " & Acc(0.3)
  For I = 1 To 10000000
    C = C + 0.0001@
  Next I
  Console.WriteLine "sum " & C
  D = 1
  For I = 1 To 100000
    D = D * 1.0001@
  Next I
  Console.WriteLine "product " & D
  For I = 1 To 1000000
    D = D * 1.0001@ / 1.0001@
  Next I
  Console.WriteLine "back " & D
End Sub
