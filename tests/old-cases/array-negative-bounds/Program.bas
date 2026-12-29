Function Main() As Long
  Dim C(-3 To 3) As Integer
  C(-3) = 2
  C(3) = 5
  Main = C(-3) + C(3)
End Function
