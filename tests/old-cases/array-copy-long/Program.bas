Function Main() As Long
  Dim A() As Long
  Dim B() As Long
  Dim S() As String
  Dim T() As String
  Dim N As Long
  ReDim A(1 To 10000000)
  A(10000000) = 5
  B = A
  If (B(10000000) <> 5) Then Exit Function
  ReDim S(1 To 1000000)
  For N = 1 To 1000000
    S(N) = "s"
  Next N
  T = S
  If (T(1000000) <> "s") Or (UBound(T) <> 1000000) Then Exit Function
  Main = 1
End Function
