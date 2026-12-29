Private Function Try(ByVal Text As String) As String
  On Error GoTo Failed
  Err.Raise 513, , "Custom " & Text
  Exit Function
Failed:
  Try = CStr(Err.Number) & ": " & Err.Description
  Resume Done
Done:
End Function

Function Main() As Long
  If (Try("text") <> "513: Custom text") Then Exit Function
  If (Err.Number <> 0) Or (Err.Description <> "") Then Exit Function
  Main = 1
End Function
