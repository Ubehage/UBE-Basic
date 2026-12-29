Private Function Divide(ByVal A As Long, ByVal B As Long) As String
  Dim Number As Long
  Dim Text As String

  On Error GoTo Failed
  Divide = CStr(A \ B)
  Exit Function

Failed:
  Number = Err.Number
  Text = Err.Description
  Resume Report
Report:
  Divide = "Error " & CStr(Number) & ": " & Text
End Function

Function Main() As Long
  If (Divide(7, 2) <> "3") Then Exit Function
  If (Divide(1, 0) <> "Error 11: Division by zero") Then Exit Function
  If (Err.Description <> "") Then Exit Function
  Main = 1
End Function
