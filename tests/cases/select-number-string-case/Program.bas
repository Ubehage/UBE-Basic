Function Main() As Long
  Dim N As Long
  N = 2
  On Error Resume Next
  Select Case N
    Case 1 To "x"
      Main = 1
    Case Else
      Main = Err.Number
  End Select
End Function
