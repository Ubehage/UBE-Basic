Private Sub Fail(ByVal Number As Long)
  Err.Raise Number, , "custom"
End Sub

Private Sub Again()
  Err.Raise Err.Number
End Sub

Private Sub Other()
  Err.Raise 1001
End Sub

Function Main() As Long
  On Error Resume Next
  Dim L As Long
  Fail 1000
  Again
  If (Err.Number <> 1000) Or (Err.Description <> "custom") Then Exit Function
  Other
  If (Err.Number <> 1001) Or (Err.Description <> "Application-defined or object-defined error") Then Exit Function
  Fail 6
  L = 2147483647
  L = L + 1
  If (Err.Number <> 6) Or (Err.Description <> "Overflow") Then Exit Function
  Fail 6
  On Error GoTo 0
  If (Err.Number <> 0) Or (Err.Description <> "") Then Exit Function
  Main = 1
End Function
