Type Box
  A() As Long
End Type
Dim Boxes(1 To 20000) As Box
Function Main() As Long
  Dim I As Long, S As Long, B As Box
  ReDim B.A(0 To 3) As Long
  B.A(3) = 1
  For I = 1 To 20000
    Boxes(I) = B
  Next I
  For I = 1 To 20000
    S = S + Boxes(I).A(3)
  Next I
  Main = S + Err * 100000
End Function
