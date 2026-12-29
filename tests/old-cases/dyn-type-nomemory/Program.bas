Type TT
  V() As Long
End Type

Function Main() As Long
  Dim A As TT
  Dim B As TT
  Dim C As TT
  Dim R As Long
  Dim I As Long
  On Error Resume Next
  ReDim A.V(1 To 6000000)
  B = A
  R = Err.Number
  C = A
  R = (R * 10) + Err.Number
  Err.Clear
  I = UBound(C.V)
  R = (R * 10) + Err.Number
  Err.Clear
  Erase B.V
  C = A
  R = (R * 10) + Err.Number + UBound(C.V) - 6000000
  Main = R
End Function
