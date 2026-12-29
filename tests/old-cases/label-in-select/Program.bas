Function Main() As Long
  Dim N As Long
  N = 2
  Select Case N
    Case 1
      GoTo Out
    Case 2
Two:
      Main = Main + 10
      If Main < 30 Then GoTo Two
  End Select
Out:
End Function
