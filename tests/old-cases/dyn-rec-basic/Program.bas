Type TR
  L As Long
  S As String
  V(1 To 2) As Integer
End Type

Function Main() As Long
  Dim A() As TR
  Dim T As TR
  Dim R As Long
  ReDim A(1 To 3)
  R = A(2).L + Len(A(2).S)
  A(1).L = 1
  A(1).S = "one"
  A(3).S = "three"
  A(3).V(2) = 32
  ReDim Preserve A(1 To 2)
  ReDim Preserve A(1 To 3)
  R = R + (A(1).L * 1000) + (Len(A(1).S) * 100) + (Len(A(3).S) * 10) + A(3).V(2)
  T.S = "tee"
  T.L = 4
  A(2) = T
  T.S = "changed"
  R = (R * 10) + Len(A(2).S)
  R = (R * 10) + A(2).L
  T = A(1)
  R = (R * 10) + Len(T.S)
  ReDim A(0 To 1, 1 To 2)
  A(1, 2).L = 9
  R = (R * 10) + A(1, 2).L + UBound(A, 2) - 2
  Erase A
  ReDim A(1 To 2)
  With A(2)
    .L = 5
    .S = "ab"
  End With
  R = (R * 10) + A(2).L + Len(A(2).S)
  Main = R
End Function
