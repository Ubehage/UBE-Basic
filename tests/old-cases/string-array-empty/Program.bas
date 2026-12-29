Function Main() As Long
  Dim A(2) As String
  If A(1) = "" Then Main = Main + 1
  If Len(A(1)) = 0 Then Main = Main + 2
  If LenB(A(2)) = 0 Then Main = Main + 4
  If ("[" & A(0) & "]") = "[]" Then Main = Main + 8
End Function
