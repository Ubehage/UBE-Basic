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
  Dim T(2) As TA, I As Long
  I = 1
  With T(I)
    I = 2
    .L = 7
  End With
  Main = T(1).L * 10 + T(2).L
End Function
