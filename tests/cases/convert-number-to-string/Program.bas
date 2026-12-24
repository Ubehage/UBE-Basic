Private Passed As Long

Function Name(ByVal N As Long) As String
  On Error Resume Next
  Name = N
End Function

Function Main() As Long
  On Error Resume Next
  Dim S As String
  Dim L As Long, I As Integer, B As Byte, T As Boolean, Q As LongLong
  Dim A(2) As String
  L = 123: S = L: If S = "123" Then Passed = Passed + 1
  L = -45: S = L: If S = "-45" Then Passed = Passed + 1
  S = L + 1: If S = "-44" Then Passed = Passed + 1
  I = -7: S = I: If S = "-7" Then Passed = Passed + 1
  B = 200: S = B: If S = "200" Then Passed = Passed + 1
  T = True: S = T: If S = "True" Then Passed = Passed + 1
  S = (1 = 2): If S = "False" Then Passed = Passed + 1
  S = 5: If S = "5" Then Passed = Passed + 1
  Q = -9223372036854775807 - 1: S = Q: If S = "-9223372036854775808" Then Passed = Passed + 1
  A(1) = 77: If A(1) = "77" Then Passed = Passed + 1
  If Name(12) = "12" Then Passed = Passed + 1
  S = "kept": Err.Clear: S = 9223372036854775807 + 1: If Err.Number = 6 And S = "kept" Then Passed = Passed + 1
  S = 0: If S = "0" And Len(S) = 1 Then Passed = Passed + 1
  Main = Passed
End Function
