Option Base 1
Function Main() As Long
  On Error Resume Next
  Dim A(3) As Long
  Dim I As Long, E As Long
  A(I) = 1
  E = Err
  A(1) = 2
  A(3) = 5
  Main = E * 1000 + A(1) * 100 + A(3) * 10 + VarPtr(A(3)) - VarPtr(A(1))
End Function
