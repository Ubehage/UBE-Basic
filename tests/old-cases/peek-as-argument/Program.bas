Function Twice(V As Long) As Long
  Twice = V * 2
End Function
Function Same(ByVal P As LongPtr) As LongPtr
  Same = P
End Function
Function Main() As Long
  Dim L As Long
  L = 20
  Main = Twice(PeekLong(VarPtr(L))) + PeekByte(Same(VarPtr(L)))
End Function
