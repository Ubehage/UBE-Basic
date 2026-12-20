Function Main() As Long
  Dim S As String
  S = "7"
  On Error Resume Next
  Err.Raise S
  Main = Err.Number
End Function
