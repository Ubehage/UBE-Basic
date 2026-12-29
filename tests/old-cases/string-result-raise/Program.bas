Function Fails() As String
  Fails = "partial"
  Err.Raise 5
End Function

Function Main() As Long
  Dim T As String
  T = "kept"
  On Error Resume Next
  T = Fails()
  If T = "kept" And Err.Number = 5 Then Main = 1
End Function
