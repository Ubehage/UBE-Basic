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
Function Fresh() As Long
  Dim T(2) As TA
  T(1).L = T(1).L + 1
  Fresh = T(1).L
End Function
Function Main() As Long
  Main = Fresh() + Fresh() * 10
End Function
