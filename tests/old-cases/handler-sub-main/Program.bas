Sub Main()
  Dim X As Long
  On Error GoTo Fail
  X = 1 \ X
  Exit Sub
Fail:
  Resume Next
End Sub
