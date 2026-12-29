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
  With O(1)
    .A.L = 3
    With .A
      .L = .L + 1
    End With
    .N = 2
  End With
  Main = O(1).A.L * 10 + O(1).N
End Function
