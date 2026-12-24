Function Main() As Long
  On Error Resume Next
  Dim M(1 To 2, 1 To 2) As String
  Dim D() As String
  Dim S As String
  S = "unset"
  S = Join(M, ",")
  If (Err.Number <> 5) Or (S <> "unset") Then Exit Function
  Err.Clear
  ReDim D(1 To 2, 0 To 1)
  S = Join(D)
  If (Err.Number = 5) And (S = "unset") Then Main = 1
End Function
