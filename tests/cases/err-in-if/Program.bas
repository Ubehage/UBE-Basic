Function Main() As Long
  On Error Resume Next
  Dim X As Long
  If Err Then Main = 1 Else Main = 2
  X = 1 \ X
  If Err Then Main = Main * 1
End Function
