Function Main() As Long
  Dim X As Long
  On Error GoTo Fail
  If 1 \ X = 0 Then Main = Main + 1 Else Main = Main + 2
  Main = Main + 10
  Exit Function
Fail:
  Main = Main + 100
  Resume Next
End Function
