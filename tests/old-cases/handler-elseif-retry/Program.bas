Function Main() As Long
  Dim X As Long
  On Error GoTo Fail
  If X = 1 Then
    Main = 1
  ElseIf 1 \ X = 1 Then
    Main = Main + 3
  Else
    Main = 50
  End If
  Exit Function
Fail:
  X = 1
  Resume
End Function
