Function Main() As Long
  On Error Resume Next
  Dim A(2) As String
  Dim X As String
  Dim I As Long
  I = 3
  X = "none"
  X = A(I)
  If Err.Number = 9 And X = "none" Then Main = 1
  Err.Clear
  A(I) = "w"
  If Err.Number = 9 Then Main = Main + 2
  Err.Clear
  I = -1
  A(I) = "w" & X
  If Err.Number = 9 Then Main = Main + 4
End Function
