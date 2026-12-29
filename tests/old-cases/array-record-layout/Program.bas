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
  Dim T(2) As TA
  Main = (VarPtr(T(1)) - VarPtr(T(0))) * 10 + VarPtr(T(1).L) - VarPtr(T(1))
End Function
