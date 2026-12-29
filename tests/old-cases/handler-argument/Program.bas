Dim Calls As Long
Sub S(ByVal V As Long)
  Calls = Calls + 1
End Sub
Function Main() As Long
  Dim X As Long
  On Error GoTo Fail
  S 1 \ X
  S 1
  Main = Main + Calls
  Exit Function
Fail:
  Main = 2
  Resume Next
End Function
