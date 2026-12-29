Function Keep() As Long
  Dim L As String
  Keep = Len(L)
  L = "abc"
End Function

Function Main() As Long
  Main = 100 + Keep() * 10 + Keep()
End Function
