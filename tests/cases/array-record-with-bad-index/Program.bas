Type TA
  B As Byte
  L As Long
End Type
Type TQ
  N As Integer
  A As TA
End Type
Sub SetRec(R As TA)
  On Error Resume Next
  R.L = 40
End Sub
Function Make(ByVal V As Long) As TA
  On Error Resume Next
  Make.L = V
End Function
Sub Bump(X As Long)
  On Error Resume Next
  X = X + 1
End Sub
Function Main() As Long
  On Error Resume Next
  Dim T(2) As TA, I As Long, A As Long
  I = 99
  With T(I)
    A = Err
    .L = 1
    Main = A * 100 + Err
  End With
End Function
