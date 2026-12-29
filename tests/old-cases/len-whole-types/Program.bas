Function Main() As Long
  Dim B As Byte, I As Integer, L As Long, Q As LongLong, P As LongPtr, F As Boolean
  L = 1234567
  Main = Len(B) + Len(I) + Len(L) + Len(Q) + Len(P) + Len(F) + LenB(B) + LenB(I) + LenB(L) + LenB(Q) + LenB(P) + LenB(F) - 8
End Function
