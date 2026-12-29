Private Passed As Long

Sub Check(ByVal Ok As Boolean)
  On Error Resume Next
  If Ok Then Passed = Passed + 1
End Sub

Function Main() As Long
  On Error Resume Next
  Dim A() As Long
  ReDim A(3)
  A(1) = 11: A(3) = 33
  ReDim Preserve A(5)
  Check A(1) = 11 And A(3) = 33 And A(5) = 0 And UBound(A) = 5
  ReDim Preserve A(2)
  Check A(1) = 11 And UBound(A) = 2
  ReDim A(1 To 2, 1 To 3)
  A(2, 3) = 23
  A(1, 1) = 11
  ReDim Preserve A(1 To 2, 1 To 5)
  Check A(2, 3) = 23 And A(1, 1) = 11 And UBound(A, 2) = 5 And A(2, 5) = 0
  ReDim Preserve A(1 To 2, 1 To 2)
  Check A(1, 1) = 11 And UBound(A, 2) = 2
  Err.Clear: ReDim Preserve A(1 To 4, 1 To 2)
  Check Err.Number = 9 And UBound(A, 1) = 2
  Err.Clear: ReDim Preserve A(0 To 2, 1 To 2)
  Check Err.Number = 9 And LBound(A, 1) = 1
  Err.Clear: ReDim Preserve A(1 To 2, 2 To 5)
  Check Err.Number = 9 And LBound(A, 2) = 1 And A(1, 1) = 11
  Err.Clear: ReDim Preserve A(1 To 10)
  Check Err.Number = 9 And UBound(A, 2) = 2
  Err.Clear: ReDim Preserve A(1 To 2, 1 To 2, 1 To 2)
  Check Err.Number = 9
  Main = Passed
End Function
