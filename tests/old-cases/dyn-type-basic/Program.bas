Type TT
  Count As Long
  V() As Long
  S() As String
  F(1 To 2) As Long
End Type

Function Main() As Long
  Dim T As TT
  Dim R As Long
  Dim I As Long
  On Error Resume Next
  I = UBound(T.V)
  R = Err.Number
  Err.Clear
  ReDim T.V(2 To 4)
  T.V(3) = 7
  ReDim Preserve T.V(2 To 5)
  T.V(5) = 1
  R = (R * 10) + LBound(T.V)
  R = (R * 10) + UBound(T.V)
  R = (R * 10) + T.V(3) + T.V(5) - 1
  ReDim T.S(1 To 2) As String
  T.S(2) = "abc"
  R = (R * 10) + Len(T.S(2))
  Erase T.V
  I = UBound(T.V)
  R = (R * 10) + Err.Number
  Err.Clear
  T.F(1) = 5
  Erase T.F
  R = (R * 10) + T.F(1) + UBound(T.F)
  With T
    ReDim .V(1 To 3)
    .V(3) = 4
    R = (R * 10) + .V(3) + UBound(.V) - 3
  End With
  Main = R
End Function
