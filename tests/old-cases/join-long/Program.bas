Function Main() As Long
  Dim A() As String
  Dim N As Long
  Dim S As String
  ReDim A(1 To 1000000)
  For N = 1 To 1000000
    A(N) = "abc"
  Next N
  S = Join(A, vbCrLf)
  If (Len(S) <> 4999998) Or (Mid$(S, 4, 2) <> vbCrLf) Or (Right$(S, 4) <> vbLf & "abc") Then Exit Function
  Main = 1
End Function
