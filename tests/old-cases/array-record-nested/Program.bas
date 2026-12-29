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
  Dim O(1) As TQ
  O(1).A.L = 6
  Main = O(1).A.L * 100 + VarPtr(O(1)) - VarPtr(O(0))
End Function
