Function Deep() As Long
  On Error Resume Next
  Deep = Deep() + 1
End Function
Function Main() As Long
  On Error Resume Next
  If Deep() > 10000 Then Main = 1
End Function
