Public Function StringCopy(ByVal X As LongPtr) As LongPtr
  StringCopy = 0
End Function

Public Function HeapAlloc(ByVal X As Long) As Long
End Function

Function Main() As Long
  Dim S As String
  Dim T As String
  S = "abc"
  T = S
  Main = Len(T)
End Function
