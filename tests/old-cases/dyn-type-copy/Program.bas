Type TI
  S As String
  N() As Long
End Type

Type TT
  V() As Long
  S() As String
  R() As TI
End Type

Dim G As TT

Function Make() As TT
  ReDim Make.V(1 To 2)
  Make.V(2) = 22
End Function

Sub Change(T As TT)
  ReDim Preserve T.V(1 To 9)
  T.V(9) = 9
End Sub

Sub Grow(X As TI)
  ReDim X.N(1 To 3)
  X.N(3) = 3
End Sub

Function Main() As Long
  Dim A As TT
  Dim B As TT
  Dim R As Long
  ReDim A.V(2 To 4)
  A.V(3) = 7
  ReDim A.S(1 To 2)
  A.S(1) = "s1"
  ReDim A.R(1 To 2)
  A.R(2).S = "r2"
  Grow A.R(2)
  B = A
  A.V(3) = 8
  A.S(1) = "changed"
  A.R(2).N(3) = 4
  R = B.V(3) + Len(B.S(1)) + B.R(2).N(3) + LBound(B.V) + UBound(B.V)
  B = B
  R = (R * 100) + B.V(3) + Len(B.R(2).S)
  A = Make()
  R = (R * 100) + A.V(2)
  Change A
  R = (R * 10) + A.V(9)
  G = A
  Erase A.V
  R = (R * 10) + UBound(G.V)
  Main = R
End Function
