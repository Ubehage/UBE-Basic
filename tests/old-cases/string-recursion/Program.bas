Function Deep(ByVal N As Long) As Long
  Dim L As String
  L = "abc"
  If N > 1 Then Deep = Deep(N - 1)
  Deep = Deep + Len(L)
End Function

Function Main() As Long
  Main = Deep(1000)
End Function
