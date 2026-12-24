Function Fails() As String
  Err.Raise 5
End Function

Function Main() As Long
  On Error Resume Next
  Select Case Fails()
    Case ""
      Main = 100
    Case Else
      Main = 1
  End Select
  Select Case "b"
    Case Fails(), "b"
      Main = Main + 2
  End Select
End Function
