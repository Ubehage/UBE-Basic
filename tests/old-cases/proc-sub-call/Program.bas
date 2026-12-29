Sub S()
End Sub
Function Main() As Long
  S
  Call S
  Call S()
  Main = 0: S: S
  If Main = 0 Then S Else S
  Main = 7
End Function
