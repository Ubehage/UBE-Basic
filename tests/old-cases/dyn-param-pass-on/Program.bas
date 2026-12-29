Sub Inner(A() As Long)
  ReDim Preserve A(1 To 5)
  A(5) = 50
End Sub

Sub Outer(A() As Long)
  Inner A
  A(1) = A(1) + 1
End Sub

Function Sum(A() As Long, ByVal N As Long) As Long
  If (N < LBound(A)) Then
    Sum = 0
  Else
    Sum = A(N) + Sum(A, N - 1)
  End If
End Function

Function Main() As Long
  Dim A() As Long
  ReDim A(1 To 2)
  A(1) = 10
  Outer A
  Main = (UBound(A) * 1000) + Sum(A, UBound(A))
End Function