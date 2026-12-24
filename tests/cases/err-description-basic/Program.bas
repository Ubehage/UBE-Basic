Private Sub Fail()
  Err.Raise 5
End Sub

Function Main() As Long
  On Error Resume Next
  Dim L As Long
  Dim Zero As Long
  If (Err.Description <> "") Then Exit Function
  Fail
  If (Err.Description <> "Invalid procedure call or argument") Then Exit Function
  L = 2147483647
  L = L + 1
  If (Err.Number <> 6) Or (Err.Description <> "Overflow") Then Exit Function
  L = 1 \ Zero
  If (Err.Description <> "Division by zero") Then Exit Function
  Err.Number = 9
  If (Err.Description <> "Subscript out of range") Then Exit Function
  Err.Number = 1000
  If (Err.Description <> "Application-defined or object-defined error") Then Exit Function
  Err.Number = 70000
  If (Err.Description <> "Application-defined or object-defined error") Then Exit Function
  Err.Number = -1
  If (Err.Description <> "Automation error") Then Exit Function
  Err.Clear
  If (Err.Description <> "") Or (Len(Err.Description) <> 0) Then Exit Function
  Main = 1
End Function
