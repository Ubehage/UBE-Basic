Function F() As Long
  Dim L As String
  L = "a"
  F = 5
  Err.Raise 9
End Function

Function Main() As Long
  On Error Resume Next
  Dim Y As Long
  Y = 1
  Y = F()
  Main = Y * 100 + Err.Number
End Function
