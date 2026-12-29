Type TA
  B As Byte
  L As Long
End Type
Dim M As Long
Function Sizes(P As TA, Q As Long, ByVal R As Integer) As Long
  Sizes = Len(P) * 1000 + LenB(P) * 100 + Len(Q) * 10 + Len(R)
End Function
Function Main() As Long
  Dim X As TA
  Main = Sizes(X, M, 3) - 5842 + Len(M)
End Function
