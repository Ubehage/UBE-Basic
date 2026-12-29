Function Main() As Long
  Dim D() As String
  Dim S As String
  S = "unset"
  S = Join(D, ",")
  If (S <> "") Or (Err.Number <> 0) Then Exit Function
  ReDim D(1 To 2)
  D(1) = "a"
  Erase D
  S = "unset"
  S = Join(D)
  If (S = "") And (Err.Number = 0) Then Main = 1
End Function
