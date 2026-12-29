Private Function Numbers(ByVal Count As Long) As Long()
  ReDim Numbers(1 To Count)
End Function


Function Main() As Long
  Dim N As Long
  N = Numbers(3)(Index:=1)
End Function
