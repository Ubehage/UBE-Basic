Sub AddOne(V As LongLong)
  V = V + 1
End Sub
Sub AddTwo(V As LongPtr)
  V = V + 2
End Sub
Function Main() As Long
  Dim P As LongPtr
  Dim L As LongLong
  P = 10
  L = 4
  AddOne P
  AddTwo L
  Main = P + L
End Function
