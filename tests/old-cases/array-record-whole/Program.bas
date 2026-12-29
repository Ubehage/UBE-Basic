Type TA
  B As Byte
  L As Long
End Type
Type TQ
  N As Integer
  A As TA
End Type
Sub SetRec(R As TA)
  R.L = 40
End Sub
Function Make(ByVal V As Long) As TA
  Make.L = V
End Function
Sub Bump(X As Long)
  X = X + 1
End Sub
Function Main() As Long
  Dim T(2) As TA, X As TA, Y As TA
  X.L = 3
  T(0) = X
  T(2).L = 9
  Y = T(2)
  Main = T(0).L * 10 + Y.L
End Function
