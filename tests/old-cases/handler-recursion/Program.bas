Function Level(ByVal N As Long) As Long
  Dim X As Long
  On Error GoTo Fail
  If N = 0 Then Exit Function
  X = 1 \ X
  Level = Level + Level(N - 1)
  Exit Function
Fail:
  Level = N
  Resume Next
End Function
Function Main() As Long
  Main = Level(5)
End Function
