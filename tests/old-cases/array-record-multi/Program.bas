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
  Dim M(1 To 2, 1 To 3) As TA
  M(2, 3).L = 5
  M(1, 2).B = 4
  Main = M(2, 3).L * 10 + M(1, 2).B + VarPtr(M(2, 1)) - VarPtr(M(1, 1)) - 8
End Function
