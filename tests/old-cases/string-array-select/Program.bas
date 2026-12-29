Private M(1 To 3) As String

Function ChangeSel() As String
  M(3) = "m"
  ChangeSel = "a"
End Function

Function Main() As Long
  M(3) = "a"
  M(2) = "b"
  Select Case M(3)
    Case "m"
      Main = 9
    Case ChangeSel()
      Main = 1
  End Select
  Select Case "b"
    Case M(1), M(2)
      Main = Main + 2
  End Select
End Function
