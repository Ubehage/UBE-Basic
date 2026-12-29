Type TX
  L As Long
End Type
Type S
  L As Long
End Type
Dim V As Long
Sub S()
  V = 4
End Sub
Function Main() As Long
  Dim TX As TX
  TX.L = 5
  S
  Main = TX.L + V
End Function
