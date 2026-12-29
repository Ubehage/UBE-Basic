Function Twice(ByVal V As Long) As Long
  Twice = V * 2
End Function

Function Main() As Long
  Dim I As Long
  Dim Sum As Long
  For I = -5 To 5
    Sum = Sum + Abs(I)
  Next I
  Main = Twice(Abs(-25)) + Sum - 30 - 15
End Function
