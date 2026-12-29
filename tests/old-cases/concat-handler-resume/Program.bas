Function Bad() As Long
  Err.Raise 9
End Function

Function Main() As Long
  Dim S As String
  On Error GoTo Handler
  S = "a" & Bad()
  If S = "" Then Main = 1
  Exit Function
Handler:
  Resume Next
End Function
