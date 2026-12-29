Option Base 1
Function Main() As Long
  Dim A(3) As String
  Dim B(-2 To 2, 4) As String
  B(-2, 1) = "low"
  B(2, 4) = "high"
  A(1) = "one"
  If LBound(A) = 1 And UBound(A) = 3 And LBound(B, 1) = -2 And UBound(B, 2) = 4 Then Main = 1
  If B(-2, 1) & B(2, 4) & A(1) = "lowhighone" Then Main = Main + 2
End Function
