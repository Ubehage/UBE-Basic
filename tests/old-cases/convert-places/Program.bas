Type TR
  L As Long
  S As String
End Type

Private Passed As Long

Function Count() As Long
  Count = "17"
End Function

Function Main() As Long
  Dim R As TR
  Dim A(2) As Long
  Dim N(2) As String
  Dim S As String
  R.L = "9": If R.L = 9 Then Passed = Passed + 1
  R.S = R.L * 2: If R.S = "18" Then Passed = Passed + 1
  A(1) = R.S: If A(1) = 18 Then Passed = Passed + 1
  N(2) = A(1) + 1: If N(2) = "19" Then Passed = Passed + 1
  If Count() = 17 Then Passed = Passed + 1
  S = "4": A(2) = S & "2": If A(2) = 42 Then Passed = Passed + 1
  A(0) = Mid$("x123y", 2, 3): If A(0) = 123 Then Passed = Passed + 1
  Main = Passed
End Function
