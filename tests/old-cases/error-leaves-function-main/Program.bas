'An error that leaves Function Main ends the program with exit code 1, whatever Main was set to.
Function Main() As Long
  Dim Z As Long
  Main = 42
  Main = 1 \ Z
End Function
