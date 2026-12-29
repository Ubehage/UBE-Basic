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
  For I = 0 To 2
    With T(I)
      .L = I + 1
    End With
  Next I
  Main = T(0).L * 100 + T(1).L * 10 + T(2).L
End Function
