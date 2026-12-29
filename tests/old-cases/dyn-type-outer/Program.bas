Type TT
  L As Long
  V() As String
End Type

Sub Fill(T As TT, ByVal N As Long)
  ReDim T.V(1 To N)
  T.V(N) = String$(N, "x")
End Sub

Function Main() As Long
  Dim L() As TT
  Dim F(1 To 2) As TT
  Dim R As Long
  Dim I As Long
  On Error Resume Next
  ReDim L(1 To 2)
  Fill L(2), 3
  ReDim Preserve L(1 To 5)
  R = Len(L(2).V(3)) + UBound(L(2).V)
  I = UBound(L(4).V)
  R = (R * 10) + Err.Number
  Err.Clear
  L(4) = L(2)
  L(2).V(3) = "y"
  R = (R * 10) + Len(L(4).V(3))
  Fill F(1), 2
  F(2) = F(1)
  Erase F
  I = UBound(F(2).V)
  R = (R * 10) + Err.Number
  Err.Clear
  ReDim Preserve L(1 To 1)
  Erase L
  R = (R * 10) + 1
  Main = R
End Function
