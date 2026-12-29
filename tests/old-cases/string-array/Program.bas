Function Main() As Long
  Dim A(3) As String
  Dim B(1 To 2, 0 To 1) As String
  A(0) = "x"
  A(1) = A(0) & "y"
  A(2) = A(1)
  A(1) = "q"
  B(2, 1) = A(0) & A(1) & A(2)
  B(1, 0) = B(2, 1)
  If B(1, 0) = "xqxy" And A(3) = "" And Len(A(2)) = 2 Then Main = 1
End Function
