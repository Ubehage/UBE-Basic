Dim G As Long
Function Count() As Long
  G = G + 1
  Count = G
End Function
Function Main() As Long
  Main = Count + Count * 10
End Function
