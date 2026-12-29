Function Main() As Long
  Dim X As Long
  On Error GoTo Fail
  X = 1 \ X
  Main = Main + 1
  Exit Function
Fail:
  Main = Main + 10
  If Main < 30 Then
    On Error GoTo -1
    X = 1 \ X
  End If
  Resume Next
End Function
