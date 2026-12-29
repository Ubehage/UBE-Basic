Private Function Numbers(ByVal Count As Long) As Long()
  ReDim Numbers(1 To Count)
End Function

Private Function One() As Long
  One = 1
End Function

Function Main() As Long
  Dim N As Long
  N = One()(1)
End Function
