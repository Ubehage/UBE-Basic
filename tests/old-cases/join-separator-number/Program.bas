Function Main() As Long
  Dim A(1 To 2) As String
  Dim S As String
  A(1) = "a"
  A(2) = "b"
  S = Join(A, 5)
  If (S = "a5b") Then Main = 1
End Function
