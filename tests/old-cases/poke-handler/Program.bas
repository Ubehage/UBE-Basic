Function Main() As Long
  On Error GoTo Failed
  PokeLong 0, 1
  Main = Main + 10
  Exit Function
Failed:
  Main = Err
  Resume Next
End Function
