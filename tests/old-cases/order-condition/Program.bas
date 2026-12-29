Function Bump(V As Long) As Long
  V = V * 10
  Bump = 1
End Function
Function Main() As Long
  Dim X As Long
  X = 5
  If X + Bump(X) = 51 Then Main = 1 Else Main = 2
End Function
