Dim Big(10000000) As Long
Function Main() As Long
  Big(10000000) = 3
  Big(0) = 1
  Main = Big(10000000) + UBound(Big) - 10000000 + Big(0)
End Function
