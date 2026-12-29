Function Safe(ByVal D As Long) As Long
  On Error GoTo Fail
  Safe = 100 \ D
  Exit Function
Fail:
  Safe = 9
End Function
Function Main() As Long
  Main = Safe(0)
End Function
