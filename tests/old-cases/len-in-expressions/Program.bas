Sub Bump(V As Long)
  V = V + 1
End Sub
Function Main() As Long
  Dim L As Long, I As Long, S As Long
  For I = 1 To Len(L)
    S = S + I
  Next I
  Bump Len(L)
  Main = S + Len((L)) * 2 + Len (L) * 3 + Len(L) \ 2 + 10
End Function
