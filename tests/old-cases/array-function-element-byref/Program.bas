Private Function Numbers(ByVal Count As Long) As Long()
  ReDim Numbers(1 To Count)
End Function

Private Sub Bump(X As Long)
  X = X + 1
End Sub

Function Main() As Long
  Dim N As Long
  Bump Numbers(2)(1)
End Function
